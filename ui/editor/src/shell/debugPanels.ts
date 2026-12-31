import { showContextMenu, type ContextMenuItem } from "../contextmenu.js";
import { localizeHostMessage } from "../hostmessagei18n.js";
import { getActiveUiLanguage, isImeComposing, uiT } from "../i18n.js";
import {
  buildLocalExpression,
  isLocalRowEditable,
  isSentinelDebuggerValue,
  isWatchOutOfActiveContext,
  isWatchRowEditable,
  normalizeLocalEditInput,
} from "../localedit.js";
import { sfSlot } from "../sf.js";

export interface LocalRow {
  expression: string;
  value: string;
  kind: string;
  depth?: number;
  expandable?: boolean;
  expanded?: boolean;
  nativeIndex?: number;
}

export interface WatchRow {
  expression: string;
  value: string;
  kind: string;
  context: string;
  depth?: number;
  expandable?: boolean;
  expanded?: boolean;
  nativeIndex?: number;
}

export interface DebugPanelsHandlers {
  toggleLocal(index: number, expression: string, depth: number, context: string | null): void;
  toggleWatch?(
    index: number,
    expression: string,
    depth: number,
    context?: string | null,
    rootOrdinal?: number,
  ): void;
  editWatch?(index: number, expression: string, context: string): void;
  deleteWatch?(index: number, expression: string, context: string): void;
  setLocalValue?(expression: string, value: string): Promise<{ ok: boolean; error?: string }>;
  notify?(text: string): void;
  runHostCommand(id: string): void;
  evaluateInImmediate(expr: string): void;
  focusEditor?: () => void;
}

interface ActiveLocalEdit {
  isWatch: boolean;
  row: HTMLElement;
  valueCell: HTMLElement;
  input: HTMLInputElement;
  rowKey: string;
  localKey: string;
  expression: string;
  originalDisplay: string;
  submitting: boolean;
}

export class DebugPanels {
  readonly localsBodyElement: HTMLElement;
  readonly watchBodyElement: HTMLElement;

  private readonly handlers: DebugPanelsHandlers;
  private readonly localsContext: HTMLElement;
  private readonly localsTable: HTMLElement;
  private readonly watchContext: HTMLElement | null;
  private readonly watchEditButton: HTMLButtonElement | null;
  private readonly watchDeleteButton: HTMLButtonElement | null;
  private readonly watchTable: HTMLElement;
  private selectedWatchRootIndex = 0;
  private lastLocalsSignature: string | null = null;
  private lastWatchesSignature: string | null = null;
  private lastLocalsState: {
    stopped: boolean;
    context: string | null;
    rows: LocalRow[];
  } = { stopped: false, context: null, rows: [] };
  private lastWatchesState: {
    stopped: boolean;
    context: string | null;
    rows: WatchRow[];
  } = { stopped: false, context: null, rows: [] };
  private activeLocalEdit: ActiveLocalEdit | null = null;
  private pendingLocalsAfterEdit: {
    stopped: boolean;
    context: string | null;
    rows: LocalRow[];
  } | null = null;
  private pendingWatchesAfterEdit: {
    stopped: boolean;
    context: string | null;
    rows: WatchRow[];
  } | null = null;

  constructor(root: HTMLElement, handlers: DebugPanelsHandlers) {
    this.handlers = handlers;
    this.localsBodyElement = root.querySelector("#locals") as HTMLElement;
    this.watchBodyElement = root.querySelector("#watch") as HTMLElement;
    this.watchContext = root.querySelector("#watch-context");
    this.watchEditButton = root.querySelector("#watch-edit");
    this.watchDeleteButton = root.querySelector("#watch-delete");
    this.watchTable = root.querySelector("#watch-table") as HTMLElement;
    this.localsContext = root.querySelector("#locals-context") as HTMLElement;
    this.localsTable = root.querySelector("#locals-table") as HTMLElement;

    this.installWatchActions(root);
    this.setLocals(false, null, []);
    this.setWatches(false, [], null);

    this.installTableContextMenu(this.localsTable, false);
    this.installTableContextMenu(this.watchTable, true);
    this.installTableNav(this.localsTable, false);
    this.installTableNav(this.watchTable, true);

    this.localsTable.addEventListener("click", (event) => {
      const target = event.target as HTMLElement;
      if (target.closest(".locals-value-input") || target.closest(".locals-toggle")) {
        return;
      }
      const valueCell = target.closest<HTMLElement>(".locals-value-editable");
      if (!valueCell) {
        return;
      }
      const row = valueCell.closest<HTMLElement>('[role="row"]:not(.locals-header)');
      if (row) {
        this.beginLocalEdit(row);
      }
    });

    this.localsTable.addEventListener("dblclick", (event) => {
      const target = event.target as HTMLElement;
      if (
        target.closest(".locals-value-input") ||
        target.closest(".locals-value-editable") ||
        target.closest(".locals-toggle")
      ) {
        return;
      }
      const row = target.closest<HTMLElement>('[role="row"]:not(.locals-header)');
      if (!row || row.dataset.placeholder === "1") {
        return;
      }
      row.querySelector<HTMLButtonElement>(".locals-toggle")?.click();
    });

    this.watchTable.addEventListener("click", (event) => {
      const target = event.target as HTMLElement;
      if (target.closest(".locals-value-input") || target.closest(".locals-toggle")) {
        return;
      }
      const row = target.closest<HTMLElement>('[role="row"]:not(.locals-header)');
      if (row) {
        const rootIdx = Number(row.dataset.rootIndex ?? "-1");
        if (rootIdx >= 0) {
          this.selectWatchRoot(rootIdx);
        }
        if (target.closest(".locals-value-editable") && row.dataset.editable === "1") {
          this.beginLocalEdit(row, true);
        }
      }
    });

    this.watchTable.addEventListener("focusin", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>(
        '[role="row"]:not(.locals-header)',
      );
      if (row) {
        const rootIdx = Number(row.dataset.rootIndex ?? "-1");
        if (rootIdx >= 0) {
          this.selectWatchRoot(rootIdx);
        }
      }
    });

    this.watchTable.addEventListener("dblclick", (event) => {
      const target = event.target as HTMLElement;
      if (
        target.closest(".locals-value-input") ||
        target.closest(".locals-value-editable") ||
        target.closest(".locals-toggle")
      ) {
        return;
      }
      const row = target.closest<HTMLElement>('[role="row"]:not(.locals-header)');
      if (!row || row.dataset.placeholder === "1") {
        return;
      }
      const depth = Number(row.dataset.depth ?? "0");
      if (depth > 0) {
        row.querySelector<HTMLButtonElement>(".locals-toggle")?.click();
        return;
      }
      const rootIdx = Number(row.dataset.rootIndex ?? "0");
      this.triggerEditWatch(rootIdx);
    });
  }

  /**
   * Replaces the Locals panel content. Stopped false is the idle state. Stopped true with no
   * rows is a break with nothing readable in scope - the panel must not claim "not stopped"
   * while the editor sits at a breakpoint, whatever the reader managed to see.
   */
  setLocals(stopped: boolean, context: string | null, rows: LocalRow[]): void {
    const prevContext = this.lastLocalsState.context;
    this.lastLocalsState = { stopped, context, rows };
    if (
      stopped &&
      context !== null &&
      this.lastWatchesState.stopped &&
      this.lastWatchesState.context === null
    ) {
      this.setWatches(true, this.lastWatchesState.rows, context);
    }

    // Keep an active inline value editor alive while stationary debug polling ticks in Break Mode (#549).
    // If Break Mode ended or the paused frame context changed, cancel immediately so stale inputs never linger.
    if (this.activeLocalEdit && !this.activeLocalEdit.isWatch) {
      if (!stopped || (prevContext !== null && context !== null && context !== prevContext)) {
        this.cancelLocalEdit(false);
      } else {
        this.pendingLocalsAfterEdit = { stopped, context, rows };
        return;
      }
    }
    if (
      this.activeLocalEdit?.isWatch &&
      (!stopped || (prevContext !== null && context !== null && context !== prevContext))
    ) {
      this.cancelLocalEdit(false);
    }

    const signature = `${getActiveUiLanguage()}\u0000${stopped ? "1" : "0"}\u0000${context ?? ""}\u0000${rows.map((r) => `${r.depth ?? 0}|${r.nativeIndex ?? ""}|${r.expression}|${r.value}|${r.kind}|${r.expandable ? "1" : "0"}|${r.expanded ? "1" : "0"}`).join("\u0001")}`;
    if (signature === this.lastLocalsSignature) {
      return;
    }
    this.lastLocalsSignature = signature;

    this.localsContext.textContent = context ?? "";
    this.localsContext.hidden = context === null;

    // Expanding a row by key redraws every row, and the twisty that was pressed is a new element:
    // the focus went to the page. It goes back to the twisty of the same row.
    const scrollTop = stopped ? this.localsTable.scrollTop : 0;
    const at = document.activeElement;
    const focused =
      at instanceof HTMLElement && this.localsTable.contains(at)
        ? (at.dataset.local ?? null)
        : null;
    const focusedWasToggle = at instanceof HTMLElement && at.classList.contains("locals-toggle");

    if (rows.length === 0) {
      const empty = document.createElement("div");
      empty.className = "locals-empty";
      empty.dataset.sf = sfSlot("xl-subgrid-table", "@empty");
      empty.textContent = stopped
        ? uiT("ui.vbide.locals.emptyStopped")
        : uiT("ui.vbide.locals.emptyIdle");
      this.localsTable.replaceChildren(empty);
      return;
    }

    const fragment = document.createDocumentFragment();
    const header = document.createElement("div");
    header.className = "locals-row locals-header";
    header.dataset.sf = sfSlot("xl-subgrid-table", "@header");
    header.setAttribute("role", "row");
    for (const title of [
      uiT("ui.vbide.locals.colExpression"),
      uiT("ui.vbide.locals.colValue"),
      uiT("ui.vbide.locals.colType"),
    ]) {
      const cell = document.createElement("span");
      cell.setAttribute("role", "columnheader");
      cell.textContent = title;
      header.appendChild(cell);
    }
    fragment.appendChild(header);

    const canEditHost = typeof this.handlers.setLocalValue === "function";
    const pathStack: string[] = [];
    for (const [index, row] of rows.entries()) {
      const depth = row.depth ?? 0;
      pathStack.length = depth;
      pathStack[depth] = row.expression;
      const localKey = pathStack.join("\0");
      const editable = canEditHost && isLocalRowEditable(row, stopped);

      const line = document.createElement("div");
      line.className = "locals-row";
      line.dataset.sf = sfSlot("xl-subgrid-table", "@row");
      line.tabIndex = 0;
      line.dataset.local = localKey;
      line.dataset.depth = String(depth);
      if (editable) {
        line.dataset.editable = "1";
        line.dataset.rawValue = row.value;
        line.dataset.kind = row.kind;
      }
      line.setAttribute("role", "row");

      const nameCell = document.createElement("span");
      nameCell.className = "locals-name";
      nameCell.dataset.sf = sfSlot("xl-subgrid-table", "@name");
      nameCell.setAttribute("role", "cell");
      nameCell.style.paddingInlineStart = `${Math.min(depth, 12) * 14}px`;
      if (row.expandable) {
        const toggle = document.createElement("button");
        toggle.className = "locals-toggle";
        toggle.dataset.sf = sfSlot("xl-subgrid-table", "@toggle");
        toggle.type = "button";
        toggle.textContent = row.expanded ? "▾" : "▸";
        toggle.setAttribute(
          "aria-label",
          row.expanded
            ? uiT("ui.vbide.shell.debugCollapseLocal", { expression: row.expression })
            : uiT("ui.vbide.shell.debugExpandLocal", { expression: row.expression }),
        );
        toggle.setAttribute("aria-expanded", String(!!row.expanded));
        toggle.addEventListener("click", () =>
          this.handlers.toggleLocal(row.nativeIndex ?? index, row.expression, depth, context),
        );
        toggle.dataset.local = localKey;
        nameCell.appendChild(toggle);
      } else {
        const spacer = document.createElement("span");
        spacer.className = "locals-toggle-spacer";
        spacer.dataset.sf = sfSlot("xl-subgrid-table", "@spacer");
        nameCell.appendChild(spacer);
      }
      const name = document.createElement("span");
      const isSyntheticPlaceholder =
        depth > 0 &&
        row.kind === "" &&
        (row.expression === "Loading members…" ||
          row.expression === "More members" ||
          row.expression === "Members");
      if (isSyntheticPlaceholder) {
        line.dataset.placeholder = "1";
      }
      name.textContent = isSyntheticPlaceholder
        ? localizeHostMessage(row.expression, uiT)
        : row.expression;
      nameCell.appendChild(name);
      line.appendChild(nameCell);

      const displayValue =
        row.value === "<unavailable>" || row.value === "Not read (time limit)"
          ? localizeHostMessage(row.value, uiT)
          : row.value;
      const valueCell = document.createElement("span");
      valueCell.setAttribute("role", "cell");
      valueCell.textContent = displayValue;
      if (editable) {
        valueCell.className = "locals-value locals-value-editable";
        valueCell.dataset.sf = sfSlot("xl-subgrid-table", "@value");
        valueCell.title = uiT("ui.vbide.locals.editValueHint");
      } else if (isSentinelDebuggerValue(row.value)) {
        valueCell.className = "watch-value-sentinel";
      }
      line.appendChild(valueCell);

      const typeCell = document.createElement("span");
      typeCell.setAttribute("role", "cell");
      typeCell.textContent = row.kind;
      line.appendChild(typeCell);

      fragment.appendChild(line);
    }

    this.localsTable.replaceChildren(fragment);
    this.localsTable.scrollTop = scrollTop;

    if (focused !== null) {
      const selector = focusedWasToggle ? ".locals-toggle" : ".locals-row";
      for (const target of this.localsTable.querySelectorAll<HTMLElement>(selector)) {
        if (target.dataset.local === focused) {
          target.focus({ preventScroll: true });
          break;
        }
      }
    }
  }

  /**
   * Opens an inline value editor inside a Break Mode Locals or Watch row (#549, #636).
   * Enter submits the VBA assignment to the host; Escape or blur cancels without modifying state.
   */
  private beginLocalEdit(row: HTMLElement, isWatch = false): void {
    const isStopped = isWatch ? this.lastWatchesState.stopped : this.lastLocalsState.stopped;
    if (!this.handlers.setLocalValue || !isStopped) {
      return;
    }
    if (row.dataset.editable !== "1") {
      return;
    }

    const localKey = row.dataset.local ?? "";
    const rowKey = (isWatch ? row.dataset.watch : row.dataset.local) ?? localKey;
    if (this.activeLocalEdit) {
      if (this.activeLocalEdit.isWatch === isWatch && this.activeLocalEdit.rowKey === rowKey) {
        this.activeLocalEdit.input.focus();
        return;
      }
      this.cancelLocalEdit(false);
    }

    const cells = [...row.querySelectorAll<HTMLElement>('[role="cell"]')];
    const firstCell = cells[0];
    const valueCell = cells[1];
    if (!firstCell || !valueCell) {
      return;
    }

    const fallbackExpr = (
      firstCell.querySelector<HTMLElement>("span:last-child")?.textContent ??
      firstCell.textContent ??
      ""
    ).trim();
    const expression = buildLocalExpression(localKey, fallbackExpr);
    if (!expression) {
      return;
    }

    const originalDisplay = valueCell.textContent ?? "";
    const initialValue = row.dataset.rawValue ?? originalDisplay;

    const input = document.createElement("input");
    input.type = "text";
    input.className = "locals-value-input";
    input.dataset.sf = sfSlot("xl-subgrid-table", "@value-input");
    input.value = initialValue;
    input.setAttribute("aria-label", uiT("ui.vbide.locals.editValueAria", { expression }));

    const edit: ActiveLocalEdit = {
      isWatch,
      row,
      valueCell,
      input,
      rowKey,
      localKey,
      expression,
      originalDisplay,
      submitting: false,
    };
    this.activeLocalEdit = edit;
    if (isWatch) {
      this.pendingWatchesAfterEdit = null;
    } else {
      this.pendingLocalsAfterEdit = null;
    }

    valueCell.classList.add("editing");
    valueCell.replaceChildren(input);

    input.addEventListener("keydown", (event) => {
      if (isImeComposing(event)) {
        return;
      }
      event.stopPropagation();
      if (event.key === "Enter") {
        event.preventDefault();
        void this.commitLocalEdit(edit);
      } else if (event.key === "Escape") {
        event.preventDefault();
        this.cancelLocalEdit(true);
      }
    });

    input.addEventListener("click", (event) => event.stopPropagation());
    input.addEventListener("dblclick", (event) => event.stopPropagation());
    input.addEventListener("blur", () => {
      if (this.activeLocalEdit === edit && !edit.submitting) {
        this.cancelLocalEdit(false);
      }
    });

    input.focus();
    input.select();
  }

  private async commitLocalEdit(edit: ActiveLocalEdit): Promise<void> {
    if (this.activeLocalEdit !== edit || edit.submitting || !this.handlers.setLocalValue) {
      return;
    }

    const normalized = normalizeLocalEditInput(edit.input.value, edit.row.dataset.kind);
    if (normalized === null) {
      this.handlers.notify?.(uiT("ui.vbide.locals.editValueInvalid"));
      this.cancelLocalEdit(true);
      return;
    }

    edit.submitting = true;
    edit.input.disabled = true;

    let result: { ok: boolean; error?: string };
    try {
      result = await this.handlers.setLocalValue(edit.expression, normalized);
    } catch (err) {
      result = {
        ok: false,
        error: err instanceof Error ? err.message : String(err),
      };
    }

    if (this.activeLocalEdit !== edit) {
      return;
    }

    const rowKey = edit.rowKey;
    const isWatch = edit.isWatch;
    edit.valueCell.classList.remove("editing");
    edit.valueCell.textContent = edit.originalDisplay;
    this.activeLocalEdit = null;

    if (!result.ok) {
      const reason = result.error
        ? localizeHostMessage(result.error, uiT)
        : uiT("ui.vbide.host.locals.assignFailed");
      this.handlers.notify?.(
        uiT("ui.vbide.locals.editValueFailed", {
          expression: edit.expression,
          error: reason,
        }),
      );
    }

    this.flushPendingAfterEdit(isWatch, rowKey);
  }

  cancelActiveInlineEdit(): void {
    if (this.activeLocalEdit) {
      this.cancelLocalEdit(false);
    }
  }

  private cancelLocalEdit(restoreFocus: boolean): void {
    const edit = this.activeLocalEdit;
    if (!edit) {
      return;
    }
    const rowKey = edit.rowKey;
    const isWatch = edit.isWatch;
    edit.valueCell.classList.remove("editing");
    edit.valueCell.textContent = edit.originalDisplay;
    this.activeLocalEdit = null;

    this.flushPendingAfterEdit(isWatch, restoreFocus ? rowKey : null);
  }

  private flushPendingAfterEdit(isWatch: boolean, focusRowKey: string | null): void {
    const pendingLocals = this.pendingLocalsAfterEdit;
    this.pendingLocalsAfterEdit = null;
    if (pendingLocals) {
      this.lastLocalsSignature = null;
      this.setLocals(pendingLocals.stopped, pendingLocals.context, pendingLocals.rows);
    }

    const pendingWatches = this.pendingWatchesAfterEdit;
    this.pendingWatchesAfterEdit = null;
    if (pendingWatches) {
      this.lastWatchesSignature = null;
      this.setWatches(pendingWatches.stopped, pendingWatches.rows, pendingWatches.context);
    }

    if (focusRowKey !== null) {
      const table = isWatch ? this.watchTable : this.localsTable;
      for (const target of table.querySelectorAll<HTMLElement>(".locals-row:not(.locals-header)")) {
        const key = isWatch ? target.dataset.watch : target.dataset.local;
        if (key === focusRowKey) {
          target.focus({ preventScroll: true });
          break;
        }
      }
    }
  }

  private topLevelWatchRows(): Array<{ rootIndex: number; nativeIndex: number; row: WatchRow }> {
    const out: Array<{ rootIndex: number; nativeIndex: number; row: WatchRow }> = [];
    let rootIndex = 0;
    for (const [index, row] of this.lastWatchesState.rows.entries()) {
      if ((row.depth ?? 0) === 0) {
        out.push({ rootIndex, nativeIndex: row.nativeIndex ?? index, row });
        rootIndex++;
      }
    }
    return out;
  }

  private selectWatchRoot(rootIndex: number): void {
    const topRows = this.topLevelWatchRows();
    if (topRows.length === 0) {
      this.selectedWatchRootIndex = 0;
      return;
    }
    const clamped = Math.max(0, Math.min(rootIndex, topRows.length - 1));
    this.selectedWatchRootIndex = clamped;
    for (const el of this.watchTable.querySelectorAll<HTMLElement>(
      '.watch-row:not(.locals-header)[data-depth="0"]',
    )) {
      const isSelected = Number(el.dataset.rootIndex ?? "-1") === clamped;
      el.classList.toggle("watch-selected", isSelected);
      el.setAttribute("aria-selected", isSelected ? "true" : "false");
    }
  }

  private triggerEditWatch(rootIndex?: number): void {
    const topRows = this.topLevelWatchRows();
    if (topRows.length === 0) {
      this.handlers.runHostCommand("editWatch");
      return;
    }
    const targetIdx = Math.max(
      0,
      Math.min(rootIndex ?? this.selectedWatchRootIndex, topRows.length - 1),
    );
    this.selectWatchRoot(targetIdx);
    const target = topRows[targetIdx]!;
    if (this.handlers.editWatch) {
      this.handlers.editWatch(target.nativeIndex, target.row.expression, target.row.context);
    } else {
      this.handlers.runHostCommand("editWatch");
    }
  }

  private triggerDeleteWatch(rootIndex?: number): void {
    const topRows = this.topLevelWatchRows();
    if (topRows.length === 0 || !this.handlers.deleteWatch) {
      return;
    }
    const targetIdx = Math.max(
      0,
      Math.min(rootIndex ?? this.selectedWatchRootIndex, topRows.length - 1),
    );
    const target = topRows[targetIdx]!;
    if (targetIdx >= topRows.length - 1 && targetIdx > 0) {
      this.selectedWatchRootIndex = targetIdx - 1;
    }
    this.handlers.deleteWatch(target.nativeIndex, target.row.expression, target.row.context);
  }

  /**
   * Replaces the Watch panel content. Configured watches render in both Design Mode and Break
   * Mode; when stopped in Break Mode, the active paused procedure context is displayed and
   * watches scoped to another procedure are highlighted (#636).
   */
  setWatches(stopped: boolean, rows: WatchRow[], context: string | null = null): void {
    const prevWatchContext = this.lastWatchesState.context;
    const effectiveContext = stopped ? (context ?? this.lastLocalsState.context) : null;
    this.lastWatchesState = { stopped, context: effectiveContext, rows };

    const topLevelCount = rows.reduce((acc, r) => acc + ((r.depth ?? 0) === 0 ? 1 : 0), 0);
    if (topLevelCount === 0) {
      this.selectedWatchRootIndex = 0;
    } else if (this.selectedWatchRootIndex >= topLevelCount) {
      this.selectedWatchRootIndex = topLevelCount - 1;
    }

    if (this.watchEditButton) {
      this.watchEditButton.disabled = topLevelCount === 0;
    }
    if (this.watchDeleteButton) {
      this.watchDeleteButton.disabled = topLevelCount === 0 || !this.handlers.deleteWatch;
    }
    if (this.watchContext) {
      this.watchContext.textContent = effectiveContext ?? "";
      this.watchContext.hidden = effectiveContext === null;
    }

    if (this.activeLocalEdit?.isWatch) {
      if (
        !stopped ||
        (prevWatchContext !== null &&
          effectiveContext !== null &&
          effectiveContext !== prevWatchContext)
      ) {
        this.cancelLocalEdit(false);
      } else {
        this.pendingWatchesAfterEdit = { stopped, context: effectiveContext, rows };
        return;
      }
    }

    const signature = `${getActiveUiLanguage()}\u0000${stopped ? "1" : "0"}\u0000${effectiveContext ?? ""}\u0000${rows.map((r) => `${r.depth ?? 0}|${r.nativeIndex ?? ""}|${r.expression}|${r.value}|${r.kind}|${r.context}|${r.expandable ? "1" : "0"}|${r.expanded ? "1" : "0"}`).join("\u0001")}`;
    if (signature === this.lastWatchesSignature) {
      return;
    }
    this.lastWatchesSignature = signature;

    const scrollTop = rows.length > 0 ? this.watchTable.scrollTop : 0;
    const at = document.activeElement;
    const focused =
      at instanceof HTMLElement && this.watchTable.contains(at) ? (at.dataset.watch ?? null) : null;
    const focusedWasToggle = at instanceof HTMLElement && at.classList.contains("locals-toggle");

    if (rows.length === 0) {
      const empty = document.createElement("div");
      empty.className = "locals-empty";
      empty.dataset.sf = sfSlot("xl-subgrid-table", "@empty");
      empty.textContent = stopped
        ? uiT("ui.vbide.watch.emptyStopped")
        : uiT("ui.vbide.watch.emptyIdle");
      this.watchTable.replaceChildren(empty);
      return;
    }

    const fragment = document.createDocumentFragment();
    const header = document.createElement("div");
    header.className = "locals-row watch-row locals-header";
    header.dataset.sf = sfSlot("xl-subgrid-table", "@header");
    header.setAttribute("role", "row");
    for (const title of [
      uiT("ui.vbide.locals.colExpression"),
      uiT("ui.vbide.locals.colValue"),
      uiT("ui.vbide.locals.colType"),
      uiT("ui.vbide.locals.colContext"),
    ]) {
      const cell = document.createElement("span");
      cell.setAttribute("role", "columnheader");
      cell.textContent = title;
      header.appendChild(cell);
    }
    fragment.appendChild(header);

    const canEditHost = typeof this.handlers.setLocalValue === "function";
    const pathStack: string[] = [];
    let rootIndex = -1;
    let currentRootOutOfScope = false;
    for (const [index, row] of rows.entries()) {
      const depth = row.depth ?? 0;
      if (depth === 0) {
        rootIndex++;
        currentRootOutOfScope =
          effectiveContext !== null &&
          isWatchOutOfActiveContext(row.context, effectiveContext, stopped);
      }
      pathStack.length = depth;
      pathStack[depth] = row.expression;
      const localKey = pathStack.join("\0");
      const watchKey = `${rootIndex}|${localKey}`;
      const qualifiedExpr = buildLocalExpression(localKey, row.expression);
      const editable =
        canEditHost && isWatchRowEditable(row, stopped, qualifiedExpr, currentRootOutOfScope);

      const line = document.createElement("div");
      line.className = "locals-row watch-row";
      if (depth === 0) {
        const isSelected = rootIndex === this.selectedWatchRootIndex;
        line.classList.toggle("watch-selected", isSelected);
        line.setAttribute("aria-selected", isSelected ? "true" : "false");
      }
      line.dataset.sf = sfSlot("xl-subgrid-table", "@row");
      line.tabIndex = 0;
      line.dataset.watch = watchKey;
      line.dataset.rootIndex = String(Math.max(0, rootIndex));
      line.dataset.local = localKey;
      line.dataset.depth = String(depth);
      if (editable) {
        line.dataset.editable = "1";
        line.dataset.rawValue = row.value;
        line.dataset.kind = row.kind;
      }
      line.setAttribute("role", "row");

      const nameCell = document.createElement("span");
      nameCell.className = "locals-name";
      nameCell.dataset.sf = sfSlot("xl-subgrid-table", "@name");
      nameCell.setAttribute("role", "cell");
      nameCell.style.paddingInlineStart = `${Math.min(depth, 12) * 14}px`;
      const rowRootOrdinal = rootIndex;
      const rowContext = row.context;
      if (row.expandable && this.handlers.toggleWatch) {
        const toggle = document.createElement("button");
        toggle.className = "locals-toggle";
        toggle.dataset.sf = sfSlot("xl-subgrid-table", "@toggle");
        toggle.type = "button";
        toggle.textContent = row.expanded ? "▾" : "▸";
        toggle.setAttribute(
          "aria-label",
          row.expanded
            ? uiT("ui.vbide.shell.debugCollapseLocal", { expression: row.expression })
            : uiT("ui.vbide.shell.debugExpandLocal", { expression: row.expression }),
        );
        toggle.setAttribute("aria-expanded", String(!!row.expanded));
        toggle.addEventListener("click", (event) => {
          event.stopPropagation();
          this.handlers.toggleWatch?.(
            row.nativeIndex ?? index,
            row.expression,
            depth,
            rowContext,
            rowRootOrdinal,
          );
        });
        toggle.dataset.watch = watchKey;
        nameCell.appendChild(toggle);
      } else {
        const spacer = document.createElement("span");
        spacer.className = "locals-toggle-spacer";
        spacer.dataset.sf = sfSlot("xl-subgrid-table", "@spacer");
        nameCell.appendChild(spacer);
      }
      const name = document.createElement("span");
      const isSyntheticPlaceholder =
        depth > 0 &&
        row.kind === "" &&
        (row.expression === "Loading members…" ||
          row.expression === "More members" ||
          row.expression === "Members");
      if (isSyntheticPlaceholder) {
        line.dataset.placeholder = "1";
      }
      name.textContent = isSyntheticPlaceholder
        ? localizeHostMessage(row.expression, uiT)
        : row.expression;
      nameCell.appendChild(name);
      line.appendChild(nameCell);

      const displayValue =
        row.value === "<unavailable>" || row.value === "Not read (time limit)"
          ? localizeHostMessage(row.value, uiT)
          : row.value;
      const valueCell = document.createElement("span");
      valueCell.setAttribute("role", "cell");
      valueCell.textContent = displayValue;
      if (editable) {
        valueCell.className = "locals-value locals-value-editable";
        valueCell.dataset.sf = sfSlot("xl-subgrid-table", "@value");
        valueCell.title = uiT("ui.vbide.locals.editValueHint");
      } else if (isSentinelDebuggerValue(row.value)) {
        valueCell.className = "watch-value-sentinel";
      }
      line.appendChild(valueCell);

      const kindCell = document.createElement("span");
      kindCell.setAttribute("role", "cell");
      kindCell.textContent = row.kind;
      line.appendChild(kindCell);

      const contextCell = document.createElement("span");
      contextCell.setAttribute("role", "cell");
      contextCell.textContent = row.context;
      if (depth === 0 && effectiveContext !== null && currentRootOutOfScope) {
        contextCell.className = "watch-context-mismatch";
        contextCell.title = uiT("ui.vbide.watch.contextMismatchHint", {
          watchContext: row.context,
          activeContext: effectiveContext,
        });
      }
      line.appendChild(contextCell);

      fragment.appendChild(line);
    }

    this.watchTable.replaceChildren(fragment);
    this.watchTable.scrollTop = scrollTop;

    if (focused !== null) {
      const selector = focusedWasToggle ? ".locals-toggle" : ".watch-row:not(.locals-header)";
      for (const target of this.watchTable.querySelectorAll<HTMLElement>(selector)) {
        if (target.dataset.watch === focused) {
          target.focus({ preventScroll: true });
          break;
        }
      }
    }
  }

  refreshLocalization(): void {
    const savedWatchContext = this.lastWatchesState.context;
    this.cancelLocalEdit(false);
    this.lastLocalsSignature = null;
    this.setLocals(
      this.lastLocalsState.stopped,
      this.lastLocalsState.context,
      this.lastLocalsState.rows,
    );

    this.lastWatchesSignature = null;
    this.setWatches(this.lastWatchesState.stopped, this.lastWatchesState.rows, savedWatchContext);
  }

  /**
   * The Watch panel's own triggers. Watches are created, edited, and deleted through the
   * editor's dialogs (decision 11: they are modal, and driving one invisibly can hang the
   * editor with no window the developer can reach), so these buttons summon those dialogs
   * directly. The panel is where a watch is looked at, so it is where the work belongs; the
   * menu route is retired with them.
   */
  private installWatchActions(root: HTMLElement): void {
    (root.querySelector("#watch-add") as HTMLButtonElement).addEventListener("click", () =>
      this.handlers.runHostCommand("addWatch"),
    );
    (root.querySelector("#watch-edit") as HTMLButtonElement).addEventListener("click", () =>
      this.triggerEditWatch(),
    );
    root
      .querySelector<HTMLButtonElement>("#watch-delete")
      ?.addEventListener("click", () => this.triggerDeleteWatch());
    (root.querySelector("#watch-quick") as HTMLButtonElement).addEventListener("click", () =>
      this.handlers.runHostCommand("quickWatch"),
    );
  }

  /** Right-click menus on Locals and Watch tables for editing, copying, or evaluating in Immediate. */
  private installTableContextMenu(table: HTMLElement, isWatch: boolean): void {
    table.addEventListener("contextmenu", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>('[role="row"]');
      if (
        !row ||
        row.dataset.placeholder === "1" ||
        row.classList.contains("debug-head") ||
        row.classList.contains("locals-header")
      ) {
        return;
      }
      const cells = [...row.querySelectorAll<HTMLElement>('[role="cell"]')];
      const firstCell = cells[0];
      const fallbackExpr = (
        firstCell?.querySelector<HTMLElement>("span:last-child")?.textContent ??
        firstCell?.textContent ??
        ""
      ).trim();
      const expr = buildLocalExpression(row.dataset.local, fallbackExpr);
      const val = (row.dataset.rawValue ?? cells[1]?.textContent ?? "").trim();
      if (!expr && !val) {
        return;
      }
      event.preventDefault();
      const items: ContextMenuItem[] = [];
      if (isWatch) {
        const rootIdx = Number(row.dataset.rootIndex ?? "0");
        this.selectWatchRoot(rootIdx);
        if (row.dataset.editable === "1" && this.handlers.setLocalValue) {
          items.push({
            label: uiT("ui.vbide.locals.editValue"),
            run: () => this.beginLocalEdit(row, true),
          });
        }
        items.push({
          label: uiT("ui.vbide.watch.editWatch"),
          run: () => this.triggerEditWatch(rootIdx),
        });
        if (this.handlers.deleteWatch) {
          items.push({
            label: uiT("ui.vbide.watch.deleteWatch"),
            run: () => this.triggerDeleteWatch(rootIdx),
          });
        }
        items.push({});
      } else if (row.dataset.editable === "1" && this.handlers.setLocalValue) {
        items.push({
          label: uiT("ui.vbide.locals.editValue"),
          run: () => this.beginLocalEdit(row, false),
        });
        items.push({});
      }
      if (val) {
        items.push({
          label: uiT("ui.vbide.locals.copyValue"),
          run: () => {
            void navigator.clipboard?.writeText(val).catch(() => {});
          },
        });
      }
      if (expr) {
        items.push({
          label: uiT("ui.vbide.locals.copyExpression"),
          run: () => {
            void navigator.clipboard?.writeText(expr).catch(() => {});
          },
        });
        items.push({});
        items.push({
          label: uiT("ui.vbide.locals.evaluateInImmediate"),
          run: () => this.handlers.evaluateInImmediate(expr),
        });
      }
      if (items.length > 0) {
        showContextMenu(event.clientX, event.clientY, items);
      }
    });
  }

  /** Full keyboard navigation for Locals and Watch tables. */
  private installTableNav(table: HTMLElement, isWatch: boolean): void {
    table.addEventListener("keydown", (event) => {
      if (isImeComposing(event)) {
        return;
      }
      if ((event.target as HTMLElement).closest(".locals-value-input")) {
        return;
      }
      const row = (event.target as HTMLElement).closest<HTMLElement>(
        '[role="row"]:not(.locals-header)',
      );
      if (!row) {
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        this.handlers.focusEditor?.();
        return;
      }
      if (event.key === "F2" && row.dataset.editable === "1") {
        event.preventDefault();
        this.beginLocalEdit(row, isWatch);
        return;
      }
      if (
        (event.ctrlKey || event.metaKey) &&
        event.key.toLowerCase() === "c" &&
        !window.getSelection()?.toString().length
      ) {
        if (row.dataset.placeholder === "1") {
          return;
        }
        const cells = [...row.querySelectorAll<HTMLElement>('[role="cell"]')];
        const val = (row.dataset.rawValue ?? cells[1]?.textContent ?? "").trim();
        if (val) {
          event.preventDefault();
          void navigator.clipboard?.writeText(val).catch(() => {});
        }
        return;
      }
      const isRtl = getComputedStyle(table).direction === "rtl";
      const expandKey = isRtl ? "ArrowLeft" : "ArrowRight";
      const collapseKey = isRtl ? "ArrowRight" : "ArrowLeft";
      const toggle = row.querySelector<HTMLButtonElement>(".locals-toggle");
      if (toggle) {
        const expanded = toggle.getAttribute("aria-expanded") === "true";
        const toggleByKey =
          (event.key === expandKey && !expanded) ||
          (event.key === collapseKey && expanded) ||
          (event.key === " " && event.target === row) ||
          (!isWatch && event.key === "Enter" && event.target === row) ||
          (isWatch &&
            event.key === "Enter" &&
            event.target === row &&
            Number(row.dataset.depth ?? "0") > 0);
        if (toggleByKey) {
          event.preventDefault();
          toggle.click();
          return;
        }
      }
      if (event.key === collapseKey) {
        const depth = Number(row.dataset.depth ?? "0");
        if (depth > 0) {
          const rows = [...table.querySelectorAll<HTMLElement>('[role="row"]:not(.locals-header)')];
          const idx = rows.indexOf(row);
          for (let i = idx - 1; i >= 0; i--) {
            if (Number(rows[i]?.dataset.depth ?? "0") === depth - 1) {
              event.preventDefault();
              rows[i]?.focus();
              return;
            }
          }
        }
      }
      if (isWatch && event.key === "Delete" && row.dataset.placeholder !== "1") {
        event.preventDefault();
        this.triggerDeleteWatch(Number(row.dataset.rootIndex ?? "0"));
        return;
      }
      if (
        isWatch &&
        event.key === "Enter" &&
        Number(row.dataset.depth ?? "0") === 0 &&
        row.dataset.placeholder !== "1"
      ) {
        event.preventDefault();
        this.triggerEditWatch(Number(row.dataset.rootIndex ?? "0"));
        return;
      }
      if (
        event.key !== "ArrowDown" &&
        event.key !== "ArrowUp" &&
        event.key !== "Home" &&
        event.key !== "End"
      ) {
        return;
      }
      const rows = [...table.querySelectorAll<HTMLElement>('[role="row"]:not(.locals-header)')];
      const idx = rows.indexOf(row);
      if (idx < 0 || rows.length === 0) {
        return;
      }
      event.preventDefault();
      const next =
        event.key === "Home"
          ? rows[0]
          : event.key === "End"
            ? rows[rows.length - 1]
            : event.key === "ArrowDown"
              ? rows[Math.min(rows.length - 1, idx + 1)]
              : rows[Math.max(0, idx - 1)];
      next?.focus();
    });
  }
}
