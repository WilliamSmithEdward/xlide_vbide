import { showContextMenu, type ContextMenuItem } from "../contextmenu.js";
import { localizeHostMessage } from "../hostmessagei18n.js";
import { getActiveUiLanguage, isImeComposing, uiT } from "../i18n.js";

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
}

export interface DebugPanelsHandlers {
  toggleLocal(index: number, expression: string, depth: number, context: string | null): void;
  runHostCommand(id: string): void;
  evaluateInImmediate(expr: string): void;
  focusEditor?: () => void;
}

export class DebugPanels {
  readonly localsBodyElement: HTMLElement;
  readonly watchBodyElement: HTMLElement;

  private readonly handlers: DebugPanelsHandlers;
  private readonly localsContext: HTMLElement;
  private readonly localsTable: HTMLElement;
  private readonly watchTable: HTMLElement;
  private lastLocalsSignature: string | null = null;
  private lastWatchesSignature: string | null = null;
  private lastLocalsState: {
    stopped: boolean;
    context: string | null;
    rows: LocalRow[];
  } = { stopped: false, context: null, rows: [] };
  private lastWatchesState: {
    stopped: boolean;
    rows: WatchRow[];
  } = { stopped: false, rows: [] };

  constructor(root: HTMLElement, handlers: DebugPanelsHandlers) {
    this.handlers = handlers;
    this.localsBodyElement = root.querySelector("#locals") as HTMLElement;
    this.watchBodyElement = root.querySelector("#watch") as HTMLElement;
    this.watchTable = root.querySelector("#watch-table") as HTMLElement;
    this.localsContext = root.querySelector("#locals-context") as HTMLElement;
    this.localsTable = root.querySelector("#locals-table") as HTMLElement;

    this.installWatchActions(root);
    this.setLocals(false, null, []);

    this.installTableContextMenu(this.localsTable);
    this.installTableContextMenu(this.watchTable);
    this.installTableNav(this.localsTable, false);
    this.installTableNav(this.watchTable, true);

    this.watchTable.addEventListener("dblclick", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>(
        '[role="row"]:not(.locals-header)',
      );
      if (row) {
        this.handlers.runHostCommand("editWatch");
      }
    });
  }

  /**
   * Replaces the Locals panel content. Stopped false is the idle state. Stopped true with no
   * rows is a break with nothing readable in scope - the panel must not claim "not stopped"
   * while the editor sits at a breakpoint, whatever the reader managed to see.
   */
  setLocals(stopped: boolean, context: string | null, rows: LocalRow[]): void {
    this.lastLocalsState = { stopped, context, rows };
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
      empty.dataset.sf = "@empty";
      empty.textContent = stopped
        ? uiT("ui.vbide.locals.emptyStopped")
        : uiT("ui.vbide.locals.emptyIdle");
      this.localsTable.replaceChildren(empty);
      return;
    }

    const fragment = document.createDocumentFragment();
    const header = document.createElement("div");
    header.className = "locals-row locals-header";
    header.dataset.sf = "@header";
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

    const pathStack: string[] = [];
    for (const [index, row] of rows.entries()) {
      const depth = row.depth ?? 0;
      pathStack.length = depth;
      pathStack[depth] = row.expression;
      const localKey = pathStack.join("\0");
      const line = document.createElement("div");
      line.className = "locals-row";
      line.dataset.sf = "@row";
      line.tabIndex = 0;
      line.dataset.local = localKey;
      line.dataset.depth = String(depth);
      line.setAttribute("role", "row");

      const nameCell = document.createElement("span");
      nameCell.className = "locals-name";
      nameCell.dataset.sf = "@name";
      nameCell.setAttribute("role", "cell");
      nameCell.style.paddingInlineStart = `${Math.min(depth, 12) * 14}px`;
      if (row.expandable) {
        const toggle = document.createElement("button");
        toggle.className = "locals-toggle";
        toggle.dataset.sf = "@toggle";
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
        spacer.dataset.sf = "@spacer";
        nameCell.appendChild(spacer);
      }
      const name = document.createElement("span");
      const isSyntheticPlaceholder =
        depth > 0 &&
        row.kind === "" &&
        (row.expression === "Loading members…" ||
          row.expression === "More members" ||
          row.expression === "Members");
      name.textContent = isSyntheticPlaceholder
        ? localizeHostMessage(row.expression, uiT)
        : row.expression;
      nameCell.appendChild(name);
      line.appendChild(nameCell);

      const displayValue =
        row.value === "<unavailable>" || row.value === "Not read (time limit)"
          ? localizeHostMessage(row.value, uiT)
          : row.value;
      for (const text of [displayValue, row.kind]) {
        const cell = document.createElement("span");
        cell.setAttribute("role", "cell");
        cell.textContent = text;
        line.appendChild(cell);
      }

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
   * Replaces the Watch panel content. Not stopped is the idle state; stopped with no rows
   * means no watches are set.
   */
  setWatches(stopped: boolean, rows: WatchRow[]): void {
    this.lastWatchesState = { stopped, rows };
    const signature = `${getActiveUiLanguage()}\u0000${stopped ? "1" : "0"}\u0000${rows.map((r) => `${r.expression}|${r.value}|${r.kind}|${r.context}`).join("\u0001")}`;
    if (signature === this.lastWatchesSignature) {
      return;
    }
    this.lastWatchesSignature = signature;

    const scrollTop = stopped ? this.watchTable.scrollTop : 0;
    const at = document.activeElement;
    const focused =
      at instanceof HTMLElement && this.watchTable.contains(at) ? (at.dataset.watch ?? null) : null;

    if (rows.length === 0) {
      const empty = document.createElement("div");
      empty.className = "locals-empty";
      empty.dataset.sf = "@empty";
      empty.textContent = stopped
        ? uiT("ui.vbide.watch.emptyStopped")
        : uiT("ui.vbide.watch.emptyIdle");
      this.watchTable.replaceChildren(empty);
      return;
    }

    const fragment = document.createDocumentFragment();
    const header = document.createElement("div");
    header.className = "locals-row watch-row locals-header";
    header.dataset.sf = "@header";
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

    for (const [index, row] of rows.entries()) {
      const watchKey = `${index}|${row.expression}|${row.context}`;
      const line = document.createElement("div");
      line.className = "locals-row watch-row";
      line.dataset.sf = "@row";
      line.tabIndex = 0;
      line.dataset.watch = watchKey;
      line.setAttribute("role", "row");

      for (const text of [row.expression, row.value, row.kind, row.context]) {
        const cell = document.createElement("span");
        cell.setAttribute("role", "cell");
        cell.textContent = text;
        line.appendChild(cell);
      }

      fragment.appendChild(line);
    }

    this.watchTable.replaceChildren(fragment);
    this.watchTable.scrollTop = scrollTop;

    if (focused !== null) {
      for (const target of this.watchTable.querySelectorAll<HTMLElement>(
        ".watch-row:not(.locals-header)",
      )) {
        if (target.dataset.watch === focused) {
          target.focus({ preventScroll: true });
          break;
        }
      }
    }
  }

  refreshLocalization(): void {
    this.lastLocalsSignature = null;
    this.setLocals(
      this.lastLocalsState.stopped,
      this.lastLocalsState.context,
      this.lastLocalsState.rows,
    );

    this.lastWatchesSignature = null;
    this.setWatches(this.lastWatchesState.stopped, this.lastWatchesState.rows);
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
      this.handlers.runHostCommand("editWatch"),
    );
    (root.querySelector("#watch-quick") as HTMLButtonElement).addEventListener("click", () =>
      this.handlers.runHostCommand("quickWatch"),
    );
  }

  /** Right-click menus on Locals and Watch tables for copying or evaluating in Immediate. */
  private installTableContextMenu(table: HTMLElement): void {
    table.addEventListener("contextmenu", (event) => {
      const row = (event.target as HTMLElement).closest<HTMLElement>('[role="row"]');
      if (!row || row.classList.contains("debug-head") || row.classList.contains("locals-header")) {
        return;
      }
      const cells = [...row.querySelectorAll<HTMLElement>('[role="cell"]')];
      const firstCell = cells[0];
      let expr = (
        firstCell?.querySelector<HTMLElement>("span:last-child")?.textContent ??
        firstCell?.textContent ??
        ""
      ).trim();
      const localPath = row.dataset.local;
      if (localPath && localPath.includes("\0")) {
        const parts = localPath
          .split("\0")
          .map((part) => part.trim())
          .filter(Boolean);
        const root = parts[0];
        if (root) {
          let qualified = root;
          for (const seg of parts.slice(1)) {
            if (seg.toLowerCase().startsWith(`${qualified.toLowerCase()}(`)) {
              qualified = seg;
            } else if (seg.startsWith("(")) {
              qualified += seg;
            } else if (/^[\p{L}_][\p{L}\p{N}\p{M}_]*$/u.test(seg)) {
              qualified += `.${seg}`;
            } else {
              qualified = seg;
            }
          }
          expr = qualified;
        }
      }
      const val = cells[1]?.textContent?.trim() ?? "";
      if (!expr && !val) {
        return;
      }
      event.preventDefault();
      const items: ContextMenuItem[] = [];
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
      if (
        (event.ctrlKey || event.metaKey) &&
        event.key.toLowerCase() === "c" &&
        !window.getSelection()?.toString().length
      ) {
        const cells = [...row.querySelectorAll<HTMLElement>('[role="cell"]')];
        const val = cells[1]?.textContent?.trim() ?? "";
        if (val) {
          event.preventDefault();
          void navigator.clipboard?.writeText(val).catch(() => {});
        }
        return;
      }
      if (!isWatch) {
        const toggle = row.querySelector<HTMLButtonElement>(".locals-toggle");
        if (toggle) {
          const expanded = toggle.getAttribute("aria-expanded") === "true";
          const isRtl = document.documentElement.dir === "rtl";
          const expandKey = isRtl ? "ArrowLeft" : "ArrowRight";
          const collapseKey = isRtl ? "ArrowRight" : "ArrowLeft";
          if (
            (event.key === expandKey && !expanded) ||
            (event.key === collapseKey && expanded) ||
            ((event.key === "Enter" || event.key === " ") && event.target === row)
          ) {
            event.preventDefault();
            toggle.click();
            return;
          }
        }
        if (event.key === "ArrowLeft") {
          const depth = Number(row.dataset.depth ?? "0");
          if (depth > 0) {
            const rows = [
              ...table.querySelectorAll<HTMLElement>('[role="row"]:not(.locals-header)'),
            ];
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
      } else if (event.key === "Enter") {
        event.preventDefault();
        this.handlers.runHostCommand("editWatch");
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
