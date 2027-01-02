import { showContextMenu, type ContextMenuItem } from "../contextmenu.js";
import {
  docKeyOf,
  isHistoryFace,
  isPowerQueryFace,
  knownFace,
  type DocumentId,
} from "../documents.js";
import {
  ALL_ZONES,
  DragCompass,
  EDGE_ZONES,
  STRIP_DRAG_REACH,
  zoneRect,
  type DropZone,
} from "../dragcompass.js";
import { uiT } from "../i18n.js";
import "../i18nCatalog.js";
import { currentSettings } from "../settings.js";
import type { EditorGroup } from "./editorgroup.js";
import type {
  DocumentDragHooks,
  DropLanding,
  PlacementHint,
  Tab,
  WorkspaceHandlers,
} from "./types.js";
import { sf } from "../sf.js";

export interface WorkspaceDragHost {
  readonly handlers: WorkspaceHandlers;
  getGroups(): readonly EditorGroup[];
  selectTab(id: DocumentId, group?: EditorGroup): void;
  closeTab(id: DocumentId, action?: string): void;
  hasClosedTab(): boolean;
  popClosedTab(): DocumentId | null;
  moveTab(
    id: DocumentId,
    from: EditorGroup,
    destination: {
      group?: EditorGroup;
      index?: number;
      split?: { of: EditorGroup; direction: Exclude<DropZone, "center"> };
    },
  ): void;
  splitLeaf(of: EditorGroup, zone: Exclude<DropZone, "center">): EditorGroup;
  dissolveEmptyGroups(): void;
  setActiveGroup(group: EditorGroup): void;
}

export class WorkspaceDragController {
  /** True from a drag until the click it would otherwise become has been swallowed. */
  private dragSuppressesClick = false;

  /** The tab whose close box the pointer went down on, held as data a rebuild cannot destroy. */
  private pressedClose: DocumentId | null = null;

  /**
   * The one bar that says where a strip drop would land. Owned here rather than per drag,
   * because at most one drag exists at a time and the bar must outlive no drag.
   */
  private dropIndicator: HTMLElement | null = null;

  /**
   * Where the NEXT arriving tab of one named document goes, one shot. A tree row dropped on
   * the workspace names a module that may have no tab yet: opening is a host round trip, and
   * when the publish finally carries the new tab, this is how it lands in the group and at
   * the index the drop chose instead of being appended to whatever group is active.
   */
  private placement: PlacementHint | null = null;
  private placementTimer: ReturnType<typeof setTimeout> | null = null;

  private activeDragEnd: (() => void) | null = null;
  private activeHostDrag: {
    move: (clientX: number, clientY: number) => void;
    drop: (clientX: number, clientY: number) => void;
    cancel: () => void;
  } | null = null;

  constructor(private readonly host: WorkspaceDragHost) {}

  getPlacement(): PlacementHint | null {
    return this.placement;
  }

  clearPlacement(dissolve: boolean): void {
    if (this.placementTimer !== null) {
      clearTimeout(this.placementTimer);
      this.placementTimer = null;
    }
    const previous = this.placement;
    this.placement = null;
    if (previous) {
      previous.group.pending = null;
      if (dissolve) {
        this.host.dissolveEmptyGroups();
      }
    }
  }

  /**
   * A drag that BRINGS a document, from outside the strips: the tree's module and procedure
   * rows. Same targets, same furniture, same landings as a tab drag.
   */
  beginDocumentDrag(
    id: DocumentId,
    label: string,
    start: PointerEvent,
    hooks: DocumentDragHooks,
  ): void {
    if (start.button !== 0) {
      return;
    }
    this.startDocumentDrag(id, label, start.clientX, start.clientY, start.pointerId, false, hooks);
  }

  /**
   * Resumes an internal XLIDE drag-and-drop gesture driven by the host when an external Windows
   * OLE drag re-enters the XLIDE viewport with the mouse button still held down.
   */
  resumeDocumentDrag(
    id: DocumentId,
    label: string,
    clientX: number,
    clientY: number,
    hooks: {
      open: () => void;
      customTarget?: {
        hover: (x: number, y: number) => string | null;
        drop: () => boolean;
        clear: () => void;
      };
    },
  ): void {
    this.startDocumentDrag(id, label, clientX, clientY, null, true, hooks);
  }

  /** Updates the active host-driven resumed drag to a new viewport position. */
  updateResumedDrag(clientX: number, clientY: number): void {
    this.activeHostDrag?.move(clientX, clientY);
  }

  /** Completes the active host-driven resumed drag at the final viewport position. */
  completeResumedDrag(clientX: number, clientY: number): void {
    this.activeHostDrag?.drop(clientX, clientY);
  }

  /** Cancels the active host-driven resumed drag without dropping. */
  cancelResumedDrag(): void {
    this.activeHostDrag?.cancel();
  }

  private landingAt(
    clientX: number,
    clientY: number,
    compass: DragCompass,
    source: { strip: HTMLElement; tab: HTMLElement; group: EditorGroup } | null,
    zonesFor: (candidate: EditorGroup) => DropZone[],
  ): DropLanding | null {
    const groups = this.host.getGroups();

    for (const candidate of groups) {
      const bounds = candidate.strip.getBoundingClientRect();
      if (
        clientY >= bounds.top - STRIP_DRAG_REACH &&
        clientY <= bounds.bottom + STRIP_DRAG_REACH &&
        clientX >= bounds.left &&
        clientX <= bounds.right
      ) {
        if (source && candidate === source.group) {
          const after = this.tabAfter(source.strip, clientX, source.tab);
          compass.clear();
          this.clearDropIndicator();
          if (after === null) {
            if (
              source.tab.parentElement !== source.strip ||
              source.strip.lastElementChild !== source.tab
            ) {
              source.strip.appendChild(source.tab);
            }
          } else if (
            after !== source.tab &&
            (source.tab.parentElement !== source.strip || source.tab.nextElementSibling !== after)
          ) {
            source.strip.insertBefore(source.tab, after);
          }
          return { strip: candidate, index: -1 };
        }

        const tabs = [...candidate.strip.querySelectorAll<HTMLElement>(".tab")];
        const after = this.tabAfter(candidate.strip, clientX, null, tabs);
        const index = after === null ? candidate.tabs.length : tabs.indexOf(after);
        compass.clear();
        this.showDropIndicator(candidate.strip, after);
        return { strip: candidate, index };
      }
    }

    let bodyHit: { candidate: EditorGroup; bounds: DOMRect } | null = null;
    for (const candidate of groups) {
      const bounds = candidate.body.getBoundingClientRect();
      if (
        clientX >= bounds.left &&
        clientX <= bounds.right &&
        clientY >= bounds.top &&
        clientY <= bounds.bottom
      ) {
        bodyHit = { candidate, bounds };
        break;
      }
    }

    this.clearDropIndicator();

    if (bodyHit) {
      const zone = compass.over(bodyHit.bounds, clientX, clientY, zonesFor(bodyHit.candidate));
      compass.preview(
        zone ? zoneRect(bodyHit.bounds, zone) : null,
        zone === "center" ? "join" : "new",
      );
      return zone ? { group: bodyHit.candidate, zone } : null;
    }

    compass.clear();
    return null;
  }

  private showDropIndicator(strip: HTMLElement, before: HTMLElement | null): void {
    if (!this.dropIndicator) {
      this.dropIndicator = document.createElement("div");
      this.dropIndicator.className = "tab-drop-indicator";
    }

    if (before) {
      if (
        this.dropIndicator.parentElement !== strip ||
        this.dropIndicator.nextElementSibling !== before
      ) {
        strip.insertBefore(this.dropIndicator, before);
      }
    } else if (
      this.dropIndicator.parentElement !== strip ||
      strip.lastElementChild !== this.dropIndicator
    ) {
      strip.appendChild(this.dropIndicator);
    }
  }

  private clearDropIndicator(): void {
    this.dropIndicator?.remove();
  }

  private startDocumentDrag(
    id: DocumentId,
    label: string,
    startX: number,
    startY: number,
    pointerId: number | null,
    hostDriven: boolean,
    hooks: DocumentDragHooks,
  ): void {
    this.activeDragEnd?.();
    let moved = false;
    let dragEnded = false;
    let drop: DropLanding | null = null;
    let ghost: HTMLElement | null = null;
    let rafId = 0;
    let pendingX = startX;
    let pendingY = startY;
    let hasPendingMove = false;
    const compass = new DragCompass();

    const applyFrame = (): void => {
      rafId = 0;
      if (dragEnded || !moved) {
        return;
      }
      hasPendingMove = false;
      const customHint = hooks.customTarget?.hover(pendingX, pendingY) ?? null;
      if (customHint !== null) {
        this.clearDropIndicator();
        drop = null;
        if (ghost) {
          ghost.textContent = customHint;
          ghost.classList.add("drag-ghost-copy");
        }
      } else {
        const holder = this.host.getGroups().find((group) => group.holds(id));
        drop = this.landingAt(pendingX, pendingY, compass, null, (candidate) =>
          holder === candidate && candidate.tabs.length === 1 ? ["center"] : ALL_ZONES,
        );
        if (ghost) {
          ghost.textContent = label;
          ghost.classList.remove("drag-ghost-copy");
        }
      }
      if (ghost) {
        ghost.style.transform = `translate3d(${pendingX + 12}px, ${pendingY + 12}px, 0)`;
      }
    };

    const activateVisuals = (x: number, y: number): void => {
      if (moved) {
        return;
      }
      moved = true;
      hooks.became?.();
      ghost = document.createElement("div");
      ghost.className = "drag-ghost";
      ghost.dataset.sf = sf("xl-drag-ghost");
      ghost.textContent = label;
      ghost.style.transform = `translate3d(${x + 12}px, ${y + 12}px, 0)`;
      document.body.appendChild(ghost);
      compass.begin(() => {
        drop = null;
        end();
      });
    };

    const matchesPointer = (event: PointerEvent): boolean =>
      pointerId === null || event.pointerId === pointerId;

    const move = (during: PointerEvent): void => {
      if (!matchesPointer(during)) {
        return;
      }
      if ((during.buttons & 1) === 0) {
        drop = null;
        end(new Event("pointercancel"));
        return;
      }
      if (
        !moved &&
        Math.abs(during.clientX - startX) < 5 &&
        Math.abs(during.clientY - startY) < 5
      ) {
        return;
      }

      if (
        hooks.leftWindow &&
        (during.clientX <= 0 ||
          during.clientY <= 0 ||
          during.clientX >= window.innerWidth ||
          during.clientY >= window.innerHeight)
      ) {
        if (!moved) {
          moved = true;
          hooks.became?.();
        }
        drop = null;
        end(new Event("pointercancel"));
        hooks.leftWindow({ shiftKey: during.shiftKey });
        return;
      }

      if (!moved) {
        activateVisuals(during.clientX, during.clientY);
      }

      pendingX = during.clientX;
      pendingY = during.clientY;
      hasPendingMove = true;
      applyFrame();
    };

    const onLeaveViewport = (leave: PointerEvent): void => {
      if (!matchesPointer(leave) || (leave.buttons & 1) === 0 || !hooks.leftWindow) {
        return;
      }
      const outside =
        leave.clientX <= 0 ||
        leave.clientY <= 0 ||
        leave.clientX >= window.innerWidth ||
        leave.clientY >= window.innerHeight;
      if (
        !moved &&
        !outside &&
        Math.abs(leave.clientX - startX) < 4 &&
        Math.abs(leave.clientY - startY) < 4
      ) {
        return;
      }
      if (!moved) {
        moved = true;
        hooks.became?.();
      }
      drop = null;
      end(new Event("pointercancel"));
      hooks.leftWindow({ shiftKey: leave.shiftKey });
    };

    const onBlur = (): void => {
      drop = null;
      end(new Event("pointercancel"));
    };

    const end = (ended?: Event): void => {
      if (ended instanceof PointerEvent && !matchesPointer(ended)) {
        return;
      }
      if (dragEnded) {
        return;
      }
      if (rafId !== 0) {
        window.cancelAnimationFrame(rafId);
        rafId = 0;
      }
      if (ended?.type !== "pointercancel" && moved && hasPendingMove) {
        if (ended instanceof PointerEvent) {
          pendingX = ended.clientX;
          pendingY = ended.clientY;
        }
        applyFrame();
      }
      dragEnded = true;
      if (this.activeDragEnd === cancelDrag) {
        this.activeDragEnd = null;
      }
      if (this.activeHostDrag === hostDragHandle) {
        this.activeHostDrag = null;
      }
      window.removeEventListener("pointermove", move);
      window.removeEventListener("pointerup", end);
      window.removeEventListener("pointercancel", end);
      window.removeEventListener("blur", onBlur);
      document.documentElement.removeEventListener("pointerleave", onLeaveViewport);
      compass.end();
      this.clearDropIndicator();
      ghost?.remove();
      ghost = null;

      if (ended?.type === "pointercancel" || !moved) {
        hooks.customTarget?.clear();
        drop = null;
        return;
      }

      if (hooks.customTarget?.drop()) {
        hooks.customTarget.clear();
        drop = null;
        return;
      }
      hooks.customTarget?.clear();

      const landing = drop;
      drop = null;
      if (!landing) {
        return;
      }

      const groups = this.host.getGroups();
      let target: EditorGroup;
      let index: number;
      if ("strip" in landing) {
        if (!groups.includes(landing.strip)) {
          return;
        }
        target = landing.strip;
        index = landing.index === -1 ? target.tabs.length : landing.index;
      } else if (landing.zone === "center") {
        if (!groups.includes(landing.group)) {
          return;
        }
        target = landing.group;
        index = landing.group.tabs.length;
      } else {
        if (!groups.includes(landing.group)) {
          return;
        }
        target = this.host.splitLeaf(landing.group, landing.zone);
        index = 0;
      }

      const holder = this.host.getGroups().find((group) => group.holds(id));
      if (holder) {
        this.host.moveTab(id, holder, { group: target, index });
      } else {
        this.clearPlacement(false);
        this.placement = { key: docKeyOf(id.module, id.project, id.face), group: target, index };
        target.pending = id;
        this.host.dissolveEmptyGroups();
        this.host.setActiveGroup(target);
        this.placementTimer = setTimeout(() => this.clearPlacement(true), 3000);
      }

      hooks.open();
    };

    const cancelDrag = (): void => {
      drop = null;
      end(new Event("pointercancel"));
    };
    const hostDragHandle = {
      move: (clientX: number, clientY: number): void => {
        if (dragEnded) {
          return;
        }
        pendingX = clientX;
        pendingY = clientY;
        hasPendingMove = true;
        if (rafId === 0) {
          rafId = window.requestAnimationFrame(applyFrame);
        }
      },
      drop: (clientX: number, clientY: number): void => {
        if (dragEnded) {
          return;
        }
        pendingX = clientX;
        pendingY = clientY;
        hasPendingMove = true;
        end();
      },
      cancel: cancelDrag,
    };
    this.activeDragEnd = cancelDrag;
    if (hostDriven) {
      this.activeHostDrag = hostDragHandle;
      activateVisuals(startX, startY);
      applyFrame();
    } else {
      window.addEventListener("pointermove", move);
      window.addEventListener("pointerup", end);
      window.addEventListener("pointercancel", end);
      window.addEventListener("blur", onBlur);
      document.documentElement.addEventListener("pointerleave", onLeaveViewport);
    }
  }

  /** Installs every strip behaviour on a group. Called once per group, from its constructor. */
  installStrip(group: EditorGroup): void {
    const strip = group.strip;

    const tabIdOf = (element: HTMLElement | null): DocumentId | null => {
      const tab = element?.closest("[data-module]") as HTMLElement | null;
      if (!tab?.dataset.module) {
        return null;
      }
      const face = knownFace(tab.dataset.face);
      return {
        module: tab.dataset.module,
        project: tab.dataset.project || null,
        ...(face ? { face } : {}),
      };
    };

    strip.addEventListener("click", (event) => {
      const target = event.target as HTMLElement;
      const id = tabIdOf(target);
      if (!id || target.closest(".tab-close") || this.dragSuppressesClick) {
        return;
      }

      this.host.selectTab(id, group);
    });

    strip.addEventListener("pointerdown", (event) => {
      if (event.button !== 0) {
        return;
      }

      const target = event.target as HTMLElement;
      this.pressedClose = target.closest(".tab-close") ? tabIdOf(target) : null;
    });

    strip.addEventListener("pointerup", (event) => {
      const pressed = this.pressedClose;
      this.pressedClose = null;

      if (!pressed || event.button !== 0) {
        return;
      }

      const target = event.target as HTMLElement;
      const under = tabIdOf(target);
      if (
        target.closest(".tab-close") &&
        under &&
        docKeyOf(under.module, under.project, under.face) ===
          docKeyOf(pressed.module, pressed.project, pressed.face)
      ) {
        this.host.closeTab(pressed);
      }
    });

    strip.addEventListener("pointercancel", () => {
      this.pressedClose = null;
    });

    strip.addEventListener("mousedown", (event) => {
      if (event.button === 1 && (event.target as HTMLElement).closest("[data-module]")) {
        event.preventDefault();
      }
    });

    strip.addEventListener("auxclick", (event) => {
      if (event.button !== 1) {
        return;
      }

      const id = tabIdOf(event.target as HTMLElement);
      if (id) {
        event.preventDefault();
        this.host.closeTab(id);
      }
    });

    strip.addEventListener("contextmenu", (event) => {
      const id = tabIdOf(event.target as HTMLElement);
      const tabBadgesHidden = currentSettings().editorHideTabProblemBadges;
      const tabBadgeToggleItems: ContextMenuItem[] =
        tabBadgesHidden && this.host.handlers.showTabProblemBadges
          ? [
              {},
              {
                label: uiT("ui.vbide.tabs.showProblemBadges"),
                run: () => this.host.handlers.showTabProblemBadges?.(),
              },
            ]
          : !tabBadgesHidden && this.host.handlers.hideTabProblemBadges
            ? [
                {},
                {
                  label: uiT("ui.vbide.settings.editorHideTabProblemBadges.label"),
                  run: () => this.host.handlers.hideTabProblemBadges?.(),
                },
              ]
            : [];

      if (!id) {
        event.preventDefault();
        const every = this.host.getGroups().flatMap((g) => [...g.tabs]);
        showContextMenu(event.clientX, event.clientY, [
          {
            label: uiT("ui.vbide.tabs.reopenClosed"),
            enabled: this.host.hasClosedTab(),
            run: () => {
              const last = this.host.popClosedTab();
              if (last) {
                this.host.handlers.activate(last);
              }
            },
          },
          {},
          {
            label: uiT("ui.vbide.tabs.menuCloseAll"),
            enabled: every.length > 0,
            run: () => every.forEach((tab) => this.host.closeTab(tab.id)),
          },
          ...tabBadgeToggleItems,
        ]);
        return;
      }

      event.preventDefault();
      const targetKey = docKeyOf(id.module, id.project, id.face);
      const others = this.host
        .getGroups()
        .flatMap((g) => g.tabs)
        .filter((tab) => docKeyOf(tab.id.module, tab.id.project, tab.id.face) !== targetKey);
      const tabIndex = group.tabs.findIndex(
        (tab) => docKeyOf(tab.id.module, tab.id.project, tab.id.face) === targetKey,
      );
      const toTheRight = tabIndex >= 0 ? group.tabs.slice(tabIndex + 1) : [];

      showContextMenu(event.clientX, event.clientY, [
        { label: uiT("ui.vbide.tabs.menuClose"), run: () => this.host.closeTab(id) },
        {
          label: uiT("ui.vbide.tabs.menuCloseOthers"),
          enabled: others.length > 0,
          run: () => others.forEach((tab) => this.host.closeTab(tab.id)),
        },
        {
          label: uiT("ui.vbide.tabs.menuCloseRight"),
          enabled: toTheRight.length > 0,
          run: () => toTheRight.forEach((tab) => this.host.closeTab(tab.id)),
        },
        {
          label: uiT("ui.vbide.tabs.menuCloseAll"),
          run: () =>
            this.host
              .getGroups()
              .flatMap((g) => [...g.tabs])
              .forEach((tab) => this.host.closeTab(tab.id)),
        },
        {},
        {
          label: uiT("ui.vbide.tabs.reopenClosed"),
          enabled: this.host.hasClosedTab(),
          run: () => {
            const last = this.host.popClosedTab();
            if (last) {
              this.host.handlers.activate(last);
            }
          },
        },
        {
          label: isPowerQueryFace(id)
            ? uiT("ui.vbide.tabs.copyQueryName")
            : uiT("ui.vbide.tabs.copyModuleName"),
          run: () => {
            void navigator.clipboard?.writeText(id.module).catch(() => {});
          },
        },
        ...(!isPowerQueryFace(id) && !isHistoryFace(id)
          ? [
              {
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
                  void win.xlideBridge?.productivity?.openDependencyGraph(id.project ?? undefined, {
                    tab: "modules",
                    focusModule: id.module,
                    initialScope: "1-hop",
                  });
                },
              },
            ]
          : []),
        ...tabBadgeToggleItems,
      ]);
    });

    this.installTabDrag(group);
  }

  /**
   * Makes the strip's tabs draggable: within the strip to reorder, onto another strip to
   * move, onto a group's body to move there or split it.
   */
  private installTabDrag(group: EditorGroup): void {
    const strip = group.strip;

    strip.addEventListener("pointerdown", (event) => {
      if (event.button !== 0) {
        return;
      }

      const target = event.target as HTMLElement;
      const tab = target.closest(".tab") as HTMLElement | null;
      if (!tab || target.closest(".tab-close") || !tab.dataset.module) {
        return;
      }

      this.activeDragEnd?.();
      if (!tab.isConnected) {
        return;
      }
      const draggedFace = knownFace(tab.dataset.face);
      const id: DocumentId = {
        module: tab.dataset.module,
        project: tab.dataset.project || null,
        ...(draggedFace ? { face: draggedFace } : {}),
      };
      const startX = event.clientX;
      const startY = event.clientY;
      const pointerId = event.pointerId;
      let moved = false;
      let drop: DropLanding | null = null;

      const compass = new DragCompass();
      let rafId = 0;
      let pendingX = startX;
      let pendingY = startY;
      let hasPendingMove = false;
      let dragEnded = false;

      const applyFrame = (): void => {
        rafId = 0;
        if (dragEnded || !moved) {
          return;
        }
        hasPendingMove = false;
        drop = this.landingAt(pendingX, pendingY, compass, { strip, tab, group }, (candidate) =>
          candidate !== group ? ALL_ZONES : group.tabs.length > 1 ? EDGE_ZONES : [],
        );
      };

      const move = (during: PointerEvent): void => {
        if (during.pointerId !== pointerId) {
          return;
        }
        if ((during.buttons & 1) === 0) {
          drop = null;
          end(new Event("pointercancel"));
          return;
        }
        if (
          !moved &&
          Math.abs(during.clientX - startX) < 5 &&
          Math.abs(during.clientY - startY) < 5
        ) {
          return;
        }

        if (!moved) {
          moved = true;
          this.dragSuppressesClick = true;
          tab.classList.add("dragging");
          compass.begin(() => {
            drop = null;
            end();
          });

          try {
            tab.setPointerCapture(pointerId);
          } catch {
            // A pointer that has already gone cannot be captured; the window listeners
            // still finish the drag.
          }
        }

        pendingX = during.clientX;
        pendingY = during.clientY;
        hasPendingMove = true;
        applyFrame();
      };

      const onBlur = (): void => {
        drop = null;
        end(new Event("pointercancel"));
      };

      const end = (ended?: Event): void => {
        if (ended instanceof PointerEvent && ended.pointerId !== pointerId) {
          return;
        }
        if (dragEnded) {
          return;
        }
        if (rafId !== 0) {
          window.cancelAnimationFrame(rafId);
          rafId = 0;
        }
        if (ended?.type !== "pointercancel" && moved && hasPendingMove) {
          if (ended instanceof PointerEvent) {
            pendingX = ended.clientX;
            pendingY = ended.clientY;
          }
          applyFrame();
        }
        dragEnded = true;
        if (this.activeDragEnd === onBlur) {
          this.activeDragEnd = null;
        }
        window.removeEventListener("pointermove", move);
        window.removeEventListener("pointerup", end);
        window.removeEventListener("pointercancel", end);
        window.removeEventListener("blur", onBlur);
        try {
          if (tab.hasPointerCapture(pointerId)) {
            tab.releasePointerCapture(pointerId);
          }
        } catch {
          // Capture already released or never acquired.
        }
        tab.classList.remove("dragging");
        compass.end();
        this.clearDropIndicator();

        if (!moved) {
          return;
        }

        if (ended?.type === "pointercancel") {
          drop = null;
          group.redrawTabs();
          setTimeout(() => {
            this.dragSuppressesClick = false;
          }, 0);
          return;
        }

        const landing = drop;
        drop = null;
        const groups = this.host.getGroups();

        if (!groups.includes(group)) {
          // Source group was dissolved while dragging; nothing left to move.
        } else if (landing && "strip" in landing) {
          if (!groups.includes(landing.strip)) {
            group.redrawTabs();
          } else if (landing.strip === group) {
            const seen = new Set<Tab>();
            const order = [...strip.querySelectorAll<HTMLElement>("[data-module]")]
              .filter((element) => !!element.dataset.module)
              .map((element) => {
                const key = docKeyOf(
                  element.dataset.module!,
                  element.dataset.project || null,
                  element.dataset.face || null,
                );
                return group.tabs.find(
                  (t) => docKeyOf(t.id.module, t.id.project, t.id.face) === key,
                )!;
              })
              .filter((one) => Boolean(one) && !seen.has(one) && Boolean(seen.add(one)));
            group.tabs = [...order, ...group.tabs.filter((one) => !seen.has(one))];
            group.redrawTabs();
          } else {
            this.host.moveTab(id, group, { group: landing.strip, index: landing.index });
          }
        } else if (landing && "group" in landing) {
          if (!groups.includes(landing.group)) {
            group.redrawTabs();
          } else if (landing.zone === "center") {
            if (landing.group !== group) {
              this.host.moveTab(id, group, { group: landing.group });
            }
          } else {
            this.host.moveTab(id, group, {
              split: { of: landing.group, direction: landing.zone },
            });
          }
        } else {
          group.redrawTabs();
        }

        setTimeout(() => {
          this.dragSuppressesClick = false;
        }, 0);
      };

      this.activeDragEnd = onBlur;
      window.addEventListener("pointermove", move);
      window.addEventListener("pointerup", end);
      window.addEventListener("pointercancel", end);
      window.addEventListener("blur", onBlur);
    });
  }

  /** The tab the dragged one should sit before at this pointer position, or null for the end. */
  private tabAfter(
    strip: HTMLElement,
    x: number,
    dragging: HTMLElement | null,
    prequeriedTabs?: readonly HTMLElement[],
  ): HTMLElement | null {
    const candidates = prequeriedTabs ?? strip.querySelectorAll<HTMLElement>(".tab");
    for (const tab of candidates) {
      if (tab === dragging) {
        continue;
      }

      const box = tab.getBoundingClientRect();
      if (x < box.left + box.width / 2) {
        return tab;
      }
    }

    return null;
  }
}
