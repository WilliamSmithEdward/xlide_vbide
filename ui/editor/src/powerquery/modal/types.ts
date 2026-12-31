import type * as monaco from "monaco-editor/editor/editor.api.js";
import type { PreviewRequestOptions } from "../pqpreview.js";
import type {
  PowerQueryMutationReply,
  PowerQueryPreviewReply,
  PowerQueryStore,
} from "../pqStore.js";

export const PQ_MODAL_URI_SCHEME = "xlide-pq-modal";

export interface PowerQueryLoadPayload {
  readonly target: "connectionOnly" | "worksheet" | "dataModel" | "worksheetAndModel";
  readonly sheet?: string;
  readonly cell?: string;
}

export interface PowerQueryModalHost {
  readonly store: PowerQueryStore;
  readonly refreshList: () => Promise<void>;
  readonly createQuery: (
    project: string,
    name: string,
    formula: string,
    description: string,
  ) => Promise<PowerQueryMutationReply>;
  readonly updateQuery: (
    project: string,
    queryName: string,
    payload: {
      formula?: string;
      description?: string;
      newName?: string;
      relatedUpdates?: { name: string; formula: string }[];
    },
  ) => Promise<PowerQueryMutationReply>;
  readonly deleteQuery: (
    project: string,
    queryName: string,
    deleteConnection: boolean,
  ) => Promise<PowerQueryMutationReply>;
  readonly refreshQuery: (project: string, queryName: string) => Promise<PowerQueryMutationReply>;
  readonly refreshAll: (project: string) => Promise<PowerQueryMutationReply>;
  readonly loadQuery: (
    project: string,
    queryName: string,
    payload: PowerQueryLoadPayload,
  ) => Promise<PowerQueryMutationReply>;
  readonly previewQuery: (
    project: string,
    queryName: string,
    opts: PreviewRequestOptions & { readonly formula?: string },
  ) => Promise<PowerQueryPreviewReply>;
  readonly openInCodeTab: (project: string, queryName: string, line?: number) => void;
  readonly syncOpenCodeModel: (project: string, queryName: string, formula: string) => void;
  readonly setCodeTabDirty?: (project: string, queryName: string, dirty: boolean) => void;
  readonly analyzeQuery?: (project: string, queryName: string, formula: string) => void;
  readonly notifyModalState?: (open: boolean) => void;
}

export interface PowerQueryModalOpenOptions {
  readonly project?: string | undefined;
  readonly queryName?: string | undefined;
  readonly inspectorTab?: "steps" | "lineage" | undefined;
}

export interface PowerQueryModalController {
  readonly open: (opts?: PowerQueryModalOpenOptions) => void;
  readonly close: () => void;
  readonly selectQuery: (project: string, queryName: string) => void;
  readonly renameProject: (oldProject: string, newProject: string) => void;
  readonly applyCurrent: () => Promise<boolean>;
  readonly isOpen: () => boolean;
  readonly state: () => { open: boolean; project: string | null; queryName: string | null };
  readonly resolveModalContext: (
    model: monaco.editor.ITextModel,
  ) => { project: string; queryName: string } | null;
}

export interface ModalDomRefs {
  readonly head: HTMLElement;
  readonly main: HTMLElement;
  readonly wbSelect: HTMLSelectElement;
  readonly fastCombineBadge: HTMLElement;
  readonly searchInput: HTMLInputElement;
  readonly treeContainer: HTMLElement;
  readonly queryCountEl: HTMLElement;
  readonly nameInput: HTMLInputElement;
  readonly renameRefsWrap: HTMLElement;
  readonly renameRefsCheck: HTMLInputElement;
  readonly descInput: HTMLInputElement;
  readonly metaLoadEl: HTMLElement;
  readonly metaGroupEl: HTMLElement;
  readonly metaRefreshedEl: HTMLElement;
  readonly applyBtn: HTMLButtonElement;
  readonly discardBtn: HTMLButtonElement;
  readonly formatBtn: HTMLButtonElement;
  readonly openTabBtn: HTMLButtonElement;
  readonly refreshBtn: HTMLButtonElement;
  readonly dupBtn: HTMLButtonElement;
  readonly copyMBtn: HTMLButtonElement;
  readonly delBtn: HTMLButtonElement;
  readonly newBtn: HTMLButtonElement;
  readonly dbWizardBtn: HTMLButtonElement;
  readonly refreshAllBtn: HTMLButtonElement;
  readonly syncBtn: HTMLButtonElement;
  readonly diagFooter: HTMLElement;
  readonly inspectorEl: HTMLElement;
  readonly inspectorToggleEl: HTMLButtonElement;
  readonly inspectorBody: HTMLElement;
  readonly modalBodyEl: HTMLElement;
  readonly maximizeBtnEl: HTMLButtonElement;
  readonly statusEl: HTMLElement;
  readonly editorStageEl: HTMLElement;
  readonly editorHost: HTMLElement;
  readonly emptyEditorEl: HTMLElement;
  readonly previewSplitterEl: HTMLElement;
  readonly setInspectorTabUi: (tab: "steps" | "lineage") => void;
  readonly retranslate: () => void;
}
