import { writeClipboardText } from "../clipboard.js";
import { showContextMenu, type ContextMenuItem } from "../contextmenu.js";
import { ComponentKind, type Explorer } from "../explorer.js";
import { isImeComposing, uiT } from "../i18n.js";
import { openConfirmModal, openModal } from "../modal.js";
import { currentSettings } from "../settings.js";
import { kindWord, tabKey, type TabIdentity } from "../shellTypes.js";

export interface BreakEditConfirmOptions {
  reason?: string | null;
  followUp?: string | null;
}

export function describeBreakEditReason(reason?: string | null): string | null {
  switch (reason) {
    case "procedureSignatureOrStructure":
      return uiT("ui.vbide.confirm.breakEditReason.procedureSignatureOrStructure");
    case "declarationsChanged":
      return uiT("ui.vbide.confirm.breakEditReason.declarationsChanged");
    case "existingLocalDeclaration":
      return uiT("ui.vbide.confirm.breakEditReason.existingLocalDeclaration");
    case "lineContinuation":
      return uiT("ui.vbide.confirm.breakEditReason.lineContinuation");
    case "blockStructure":
      return uiT("ui.vbide.confirm.breakEditReason.blockStructure");
    case "activeCallSite":
      return uiT("ui.vbide.confirm.breakEditReason.activeCallSite");
    case "largeRewrite":
      return uiT("ui.vbide.confirm.breakEditReason.largeRewrite");
    default:
      return null;
  }
}

export interface ShellModalsAndMenusHandlers {
  closeModule(name: string, project?: string, action?: string): void;
  menuClosed(): void;
  exportComponent(name: string, project?: string): void;
  openDesigner(name: string, project?: string): void;
  removeComponent(name: string, project?: string, exportFirst?: boolean): void;
  insertComponent(kind: number, project?: string): void;
  renameModule(name: string, project: string | null, newName: string): void;
  openReferenceMap?: (project?: string) => void;
  hostCommand(id: string, project?: string): void;
  getHostApp(): string;
  restorePaneDefaults(): void;
  hideExplorerProblemBadges?(): void;
  showExplorerProblemBadges?(): void;
  getExplorer(): Explorer;
}

export class ShellModalsAndMenus {
  private readonly handlers: ShellModalsAndMenusHandlers;
  /** Closes the host is holding for an answer about unsaved changes, asked one at a time. */
  private readonly closeConfirms: TabIdentity[] = [];
  /** The close currently being asked about, so a repeated Ctrl+W does not ask twice. */
  private askedCloseConfirm: TabIdentity | null = null;

  constructor(handlers: ShellModalsAndMenusHandlers) {
    this.handlers = handlers;
  }

  /**
   * The host is holding a tab close because the module has unsaved changes. Ask, and answer
   * the close with the choice: Save writes the project and closes, Don't Save puts the
   * module back to its saved text and closes, Cancel leaves everything as it is. Questions
   * queue one at a time - a Close Others across several dirty modules asks about each in
   * turn, the way answering one file at a time reads everywhere else.
   */
  confirmClose(
    name: string,
    project: string | null,
    answer?: (chosen: "save" | "discard") => void,
    face?: string,
  ): void {
    // Asking twice about the same tab answers nothing twice: a repeated Ctrl+W while the
    // question is up would otherwise queue the same question behind itself.
    const mine = tabKey({ name, project, ...(face ? { face } : {}) });
    if (
      (this.askedCloseConfirm && tabKey(this.askedCloseConfirm) === mine) ||
      this.closeConfirms.some((waiting) => tabKey(waiting) === mine)
    ) {
      return;
    }

    // `answer` is the DESIGNER tab's road. A module's unsaved text is the host's business - it
    // holds the close and asks back - but a designer document's unapplied edits live in the
    // page, so nothing host-side can know to ask. Same question, same three buttons, and the
    // caller says what Save means for the thing being closed.
    this.closeConfirms.push({
      name,
      project,
      ...(face ? { face } : {}),
      ...(answer ? { answer } : {}),
    });
    this.showNextCloseConfirm();
  }

  /** Ask before replacing the shared pane arrangement with its first-run defaults. */
  confirmRestorePaneDefaults(): void {
    openConfirmModal({
      backdropId: "restore-panes-backdrop",
      cardId: "restore-panes-card",
      label: uiT("ui.vbide.confirm.restorePanesLabel"),
      title: uiT("ui.vbide.confirm.restorePanesTitle"),
      detail: uiT("ui.vbide.confirm.restorePanesDetail"),
      defaultValue: false,
      actions: [
        {
          label: uiT("ui.vbide.confirm.cancel"),
          value: false,
          variant: "primary",
          autoFocus: true,
        },
        { label: uiT("ui.vbide.confirm.restoreDefaultsBtn"), value: true },
      ],
      onClosed: (restore) => {
        if (restore) this.handlers.restorePaneDefaults();
        this.handlers.menuClosed();
      },
    });
  }

  /** Keep the changed code visible while VBA is paused, or let the developer reset and apply it. */
  confirmBreakEdit(
    name: string,
    resetAndApply: () => void,
    options?: BreakEditConfirmOptions,
  ): void {
    if (document.getElementById("break-edit-backdrop")) {
      return;
    }
    const reasonText = describeBreakEditReason(options?.reason);
    const detail = reasonText
      ? uiT("ui.vbide.confirm.breakEditDetailWithReason", { reason: reasonText })
      : uiT("ui.vbide.confirm.breakEditDetail");
    const resetLabel =
      options?.followUp === "save" || options?.followUp === "closeSave"
        ? uiT("ui.vbide.confirm.resetAndSave")
        : options?.followUp === "compile"
          ? uiT("ui.vbide.confirm.resetAndCompile")
          : options?.followUp === "native"
            ? uiT("ui.vbide.confirm.resetAndSwitch")
            : uiT("ui.vbide.confirm.resetAndApply");
    openConfirmModal({
      backdropId: "break-edit-backdrop",
      cardId: "break-edit-card",
      label: uiT("ui.vbide.confirm.breakEditLabel"),
      title: uiT("ui.vbide.confirm.breakEditTitle", { name }),
      detail,
      defaultValue: false,
      actions: [
        {
          label: uiT("ui.vbide.confirm.keepDebugging"),
          value: false,
          variant: "primary",
          autoFocus: true,
        },
        { label: resetLabel, value: true },
      ],
      onClosed: (reset) => {
        this.handlers.menuClosed();
        if (reset) resetAndApply();
      },
    });
  }

  private explorerBadgeToggleItems(): ContextMenuItem[] {
    if (currentSettings().explorerHideProblemBadges) {
      return this.handlers.showExplorerProblemBadges
        ? [
            {},
            {
              label: uiT("ui.vbide.explorer.showProblemBadges"),
              run: () => this.handlers.showExplorerProblemBadges?.(),
            },
          ]
        : [];
    }
    return this.handlers.hideExplorerProblemBadges
      ? [
          {},
          {
            label: uiT("ui.vbide.settings.explorerHideProblemBadges.label"),
            run: () => this.handlers.hideExplorerProblemBadges?.(),
          },
        ]
      : [];
  }

  /**
   * The menu for one explorer item, shaped by what the component is. Options that make no sense
   * for the class are left out rather than disabled; the host's own operations arrive as the
   * classes grow them.
   */
  componentMenu(name: string, kind: number, x: number, y: number, project?: string): void {
    /*
     * WHAT A MENU IS FOR IS WHAT HAS NO SHORTER GESTURE (the developer, 2026-08-10).
     *
     * Open and Close were both here and both are the long way round. Clicking the row opens the
     * module, which is this product's deliberate ergonomic and the reason the tree does not ask
     * for a double click; the tab's own close box and Ctrl+W close it. A menu whose first item
     * repeats the click that opened the menu teaches a developer to stop reading it.
     *
     * What is left is what a click cannot do: rename the module across every reference to it, and
     * remove it.
     */
    const explorer = this.handlers.getExplorer();
    const items: ContextMenuItem[] = [
      // WITH THE PROJECT. Every call site outside this menu passed one and this one did not, so
      // a module named the same in two projects was renamed in whichever answered first.
      {
        label: uiT("ui.vbide.common.renameMenu"),
        run: () => this.beginRename(name, project ?? null),
      },
      {
        label: uiT("ui.vbide.explorer.exportFile"),
        run: () => this.handlers.exportComponent(name, project),
      },
      {
        label: uiT("ui.vbide.explorer.copyModuleName"),
        run: () => {
          void writeClipboardText(name);
        },
      },
    ];

    if (!project || !explorer.isProjectLocked(project)) {
      items.push({
        label: uiT("ui.vbide.depgraph.showInGraph"),
        run: () => {
          const win = window as unknown as {
            xlideBridge?: {
              productivity?: {
                openDependencyGraph(
                  project?: string,
                  options?: {
                    tab?: "modules" | "procedures";
                    focusModule?: string;
                    initialScope?: "all" | "1-hop" | "2-hop";
                  },
                ): Promise<void>;
              };
            };
          };
          void win.xlideBridge?.productivity?.openDependencyGraph(project, {
            tab: "modules",
            focusModule: name,
            initialScope: "1-hop",
          });
        },
      });
    }

    // A form's designer HAS no shorter gesture - the click opens the code-behind - so the
    // menu is exactly where it belongs by this menu's own rule.
    if (kind === ComponentKind.Form) {
      items.unshift(
        {
          label: uiT("ui.vbide.explorer.openDesigner"),
          run: () => this.handlers.openDesigner(name, project),
        },
        {},
      );
    }

    // Offer the same New Module / New Class Module / New UserForm items as the parent project
    // row (#507), matching the native VBE workflow where right-clicking any module can insert into
    // its parent project. Guarded against locked projects for safety.
    if (!project || !explorer.isProjectLocked(project)) {
      items.push({}, ...this.newComponentItems(project));
    }

    // A document module cannot be removed: ThisWorkbook and a sheet's code belong to the project
    // and the host refuses Remove on them. Left out rather than shown greyed, the way the rest of
    // this menu treats what does not apply.
    if (kind !== ComponentKind.Document) {
      items.push(
        {},
        {
          label: uiT("ui.vbide.explorer.removeComponent"),
          run: () => this.confirmRemove(name, kind, project),
        },
      );
    }

    items.push(...this.explorerBadgeToggleItems());

    // The tree marked the row this menu is about, and that mark is part of the gesture. It comes
    // back when the menu goes, however it goes, or a right-click leaves a grey row pointing at a
    // module nobody is looking at (2026-08-08).
    showContextMenu(x, y, items, () => explorer.restoreSelectionToActive());
  }

  /**
   * The project's menu: the project's own dialogs, and nothing else.
   *
   * Adding a component is the PLUS on the row, which is visible, one press, and already
   * offers the three kinds - so the right-click menu offering them too was the same list in
   * two places, with the longer path (the owner, 2026-08-20). The dialogs stay here because
   * nothing else on the row can reach them.
   */
  projectMenu(project: string, x: number, y: number): void {
    const explorer = this.handlers.getExplorer();
    const ignored = explorer.isProjectIgnored(project);
    const ignoreItem: ContextMenuItem = ignored
      ? {
          label: uiT("ui.vbide.explorer.stopIgnoringProject"),
          run: () => this.handlers.hostCommand("unignoreProject", project),
        }
      : {
          label: uiT("ui.vbide.explorer.ignoreProject"),
          run: () => this.handlers.hostCommand("ignoreProject", project),
        };

    const badgeToggleItems = this.explorerBadgeToggleItems();

    if (explorer.isProjectLocked(project)) {
      showContextMenu(x, y, [
        {
          label: uiT("ui.vbide.explorer.unlockProject"),
          run: () => this.handlers.hostCommand("unlockProject", project),
        },
        {},
        ignoreItem,
        ...badgeToggleItems,
      ]);
      return;
    }
    showContextMenu(x, y, [
      ...this.newComponentItems(project),
      {},
      {
        label: uiT("ui.vbide.explorer.references"),
        run: () => this.handlers.hostCommand("references", project),
      },
      {
        label: uiT("ui.vbide.explorer.projectProperties"),
        run: () => this.handlers.hostCommand("projectProperties", project),
      },
      {
        label: uiT("ui.vbide.toolbar.cmd.openReferenceMap"),
        run: () => this.handlers.openReferenceMap?.(project),
      },
      {
        label: uiT("ui.vbide.health.title"),
        run: () => {
          const win = window as unknown as {
            xlideBridge?: { productivity?: { openWorkbookHealth(project?: string): void } };
          };
          win.xlideBridge?.productivity?.openWorkbookHealth(project);
        },
      },
      {
        label: uiT("ui.vbide.depgraph.title"),
        run: () => {
          const win = window as unknown as {
            xlideBridge?: {
              productivity?: { openDependencyGraph(project?: string): Promise<void> };
            };
          };
          void win.xlideBridge?.productivity?.openDependencyGraph(project);
        },
      },
      {},
      ignoreItem,
      ...badgeToggleItems,
    ]);
  }

  /**
   * The component creation items shared between a project row's `+` button, its right-click
   * context menu (#483), and module row right-click context menus (#507). Keeping one list ensures
   * any future component kind is added in one place.
   */
  newComponentItems(project?: string): ContextMenuItem[] {
    const items: ContextMenuItem[] = [
      {
        label: uiT("ui.vbide.explorer.newModule"),
        run: () => this.handlers.insertComponent(1, project),
      },
      {
        label: uiT("ui.vbide.explorer.newClassModule"),
        run: () => this.handlers.insertComponent(2, project),
      },
    ];

    // Access VBA has no UserForms - its own VBE offers no Insert > UserForm - so the item
    // only exists where MSForms does. The host rides setProjects; the shim refuses kind 3
    // there as well, so hiding this is courtesy, not the guard.
    if (this.handlers.getHostApp() !== "access") {
      items.push({
        label: uiT("ui.vbide.explorer.newUserForm"),
        run: () => this.handlers.insertComponent(3, project),
      });
    }

    items.push({
      label: uiT("ui.vbide.templates.title"),
      run: () => {
        const win = window as unknown as {
          xlideBridge?: { productivity?: { openModuleTemplates(): void } };
        };
        win.xlideBridge?.productivity?.openModuleTemplates();
      },
    });

    return items;
  }

  /**
   * Renames a module, and with it everything in the project that names it.
   *
   * This used to open the Properties panel and leave the developer to retype "(Name)" - which
   * renames the component and leaves every `OldName.Something` in every other module pointing at
   * a module that no longer exists. The rename goes through the host now; the panel is still
   * where a name can be edited by hand for anyone who wants only that.
   */
  beginRename(name: string, project: string | null): void {
    if (document.getElementById("rename-module-backdrop")) {
      return;
    }

    const { card, dismiss } = openModal({
      backdropId: "rename-module-backdrop",
      cardId: "rename-module-card",
      label: uiT("ui.vbide.rename.title", { name }),
      role: "dialog",
      closed: () => this.handlers.menuClosed(),
    });

    const title = document.createElement("h2");
    title.className = "modal-title";
    title.textContent = uiT("ui.vbide.rename.title", { name });

    const detail = document.createElement("p");
    detail.className = "modal-detail";
    detail.textContent = uiT("ui.vbide.rename.detail");

    const input = document.createElement("input");
    input.type = "text";
    input.className = "modal-text-input";
    input.value = name;
    input.setAttribute("aria-label", uiT("ui.vbide.rename.inputAria"));

    const buttons = document.createElement("div");
    buttons.className = "modal-buttons";

    const commit = (): void => {
      const trimmed = input.value.trim();
      dismiss();
      if (trimmed.length === 0 || trimmed === name) {
        return;
      }
      this.handlers.renameModule(name, project, trimmed);
    };

    const ok = document.createElement("button");
    ok.type = "button";
    ok.className = "modal-button primary";
    ok.textContent = uiT("ui.vbide.themes.rename");
    ok.addEventListener("click", commit);

    const cancel = document.createElement("button");
    cancel.type = "button";
    cancel.className = "modal-button";
    cancel.textContent = uiT("ui.vbide.common.cancel");
    cancel.addEventListener("click", () => dismiss());

    input.addEventListener("keydown", (event) => {
      if (isImeComposing(event)) {
        return;
      }
      if (event.key === "Enter") {
        event.preventDefault();
        commit();
      }
    });

    buttons.append(ok, cancel);
    card.append(title, detail, input, buttons);
    input.focus();
    input.select();
  }

  private showNextCloseConfirm(): void {
    if (document.getElementById("close-confirm-backdrop")) {
      return;
    }

    const asked = this.closeConfirms.shift();
    if (!asked) {
      return;
    }

    this.askedCloseConfirm = asked;

    const shownName =
      asked.face === "design"
        ? `${asked.name} [Design]`
        : asked.face === "pq"
          ? `${asked.name} [PQ]`
          : asked.name;

    openConfirmModal<"save" | "discard" | null>({
      backdropId: "close-confirm-backdrop",
      cardId: "close-confirm-card",
      label: uiT("ui.vbide.confirm.unsavedLabel"),
      titleId: "close-confirm-title",
      title:
        asked.face === "pq"
          ? uiT("ui.vbide.confirm.closeApplyPqTitle", { name: shownName })
          : uiT("ui.vbide.confirm.closeSaveTitle", { name: shownName }),
      detailId: "close-confirm-detail",
      detail:
        asked.face === "pq"
          ? uiT("ui.vbide.confirm.closeApplyPqDetail")
          : uiT("ui.vbide.confirm.closeSaveDetail"),
      buttonsId: "close-confirm-buttons",
      defaultValue: null,
      actions: [
        {
          label: uiT("ui.vbide.confirm.save"),
          value: "save",
          variant: "primary",
          extraClass: "close-confirm-button",
          autoFocus: true,
        },
        {
          label: uiT("ui.vbide.confirm.dontSave"),
          value: "discard",
          extraClass: "close-confirm-button",
        },
        {
          label: uiT("ui.vbide.confirm.cancel"),
          value: null,
          extraClass: "close-confirm-button",
        },
      ],
      onClosed: (action) => {
        this.askedCloseConfirm = null;

        if (action) {
          if (asked.answer) {
            asked.answer(action);
          } else {
            this.handlers.closeModule(asked.name, asked.project ?? undefined, action);
            // Saving one VBA module persists the entire workbook, so queued VBA close-confirm
            // prompts for sibling tabs in the same workbook re-check on the host FIFO instead of
            // popping a redundant modal (or popping over Excel's Save As dialog) (#670).
            if (action === "save" && !asked.face) {
              const savedProject = (asked.project ?? "").toLowerCase();
              const sameBook: TabIdentity[] = [];
              for (let i = this.closeConfirms.length - 1; i >= 0; i--) {
                const queued = this.closeConfirms[i]!;
                if (
                  !queued.face &&
                  !queued.answer &&
                  (queued.project ?? "").toLowerCase() === savedProject
                ) {
                  sameBook.unshift(queued);
                  this.closeConfirms.splice(i, 1);
                }
              }
              for (const sibling of sameBook) {
                this.handlers.closeModule(sibling.name, sibling.project ?? undefined);
              }
            }
          }
        }

        if (this.closeConfirms.length > 0) {
          this.showNextCloseConfirm();
        } else {
          // The question took focus; the editor is where it belongs afterwards.
          this.handlers.menuClosed();
        }
      },
    });
  }

  /**
   * Asks before removing a component, because nothing brings one back.
   *
   * The editor's undo stack is per module and dies with the module, so a removal is not undoable
   * by any route the developer has - not Ctrl+Z, not closing the project without saving once the
   * host has written it. That is the whole reason this asks at all, and the reason Cancel is what
   * has focus: the safe answer is the one a stray Return should pick.
   */
  private confirmRemove(name: string, kind: number, project?: string): void {
    openConfirmModal<"cancel" | "remove" | "exportAndRemove">({
      backdropId: "remove-confirm-backdrop",
      cardId: "remove-confirm-card",
      label: uiT("ui.vbide.remove.dialogLabel"),
      titleId: "remove-confirm-title",
      title: uiT("ui.vbide.remove.title", { name }),
      detailId: "remove-confirm-detail",
      detail: uiT("ui.vbide.remove.detail", {
        kind: kindWord(kind),
        fromProject: project ? ` (${project})` : "",
      }),
      buttonsId: "remove-confirm-buttons",
      defaultValue: "cancel",
      actions: [
        { label: uiT("ui.vbide.remove.confirm"), value: "remove", variant: "danger" },
        { label: uiT("ui.vbide.remove.exportAndRemove"), value: "exportAndRemove" },
        { label: uiT("ui.vbide.common.cancel"), value: "cancel", autoFocus: true },
      ],
      onClosed: (action) => {
        if (action === "remove") {
          this.handlers.removeComponent(name, project, false);
        } else if (action === "exportAndRemove") {
          this.handlers.removeComponent(name, project, true);
        }

        // The question took focus; the editor is where it belongs afterwards.
        this.handlers.menuClosed();
      },
    });
  }

  /** Context menu on an unfolded procedure row inside the Explorer tree. */
  procedureMenu(
    module: string,
    procedure: string,
    line: number,
    project: string | null,
    x: number,
    y: number,
    openLine: (module: string, line: number, project?: string) => void,
  ): void {
    const explorer = this.handlers.getExplorer();
    const proj = project ?? undefined;
    const win = window as unknown as {
      xlideBridge?: {
        productivity?: {
          showCallHierarchy(mod?: string, proc?: string): boolean;
          openDependencyGraph(
            p?: string,
            options?: {
              tab?: "modules" | "procedures";
              focusModule?: string;
              initialScope?: "all" | "1-hop" | "2-hop";
              focusProcedure?: { module: string; procedure: string };
            },
          ): Promise<void>;
        };
      };
    };

    const items: ContextMenuItem[] = [
      {
        label: uiT("ui.vbide.common.goTo"),
        run: () => openLine(module, line, proj),
      },
      {
        label: uiT("ui.vbide.common.copyName"),
        run: () => {
          void writeClipboardText(procedure);
        },
      },
    ];

    if (!proj || !explorer.isProjectLocked(proj)) {
      items.push(
        {},
        {
          label: uiT("ui.vbide.depgraph.showProcInGraph"),
          run: () => {
            void win.xlideBridge?.productivity?.openDependencyGraph(proj, {
              tab: "procedures",
              focusProcedure: { module, procedure },
            });
          },
        },
        {
          label: uiT("ui.vbide.action.showCallHierarchy"),
          run: () => {
            win.xlideBridge?.productivity?.showCallHierarchy(module, procedure);
          },
        },
        {
          label: uiT("ui.vbide.depgraph.showModuleInModules", { module }),
          run: () => {
            void win.xlideBridge?.productivity?.openDependencyGraph(proj, {
              tab: "modules",
              focusModule: module,
              initialScope: "1-hop",
            });
          },
        },
      );
    }

    showContextMenu(x, y, items);
  }
}
