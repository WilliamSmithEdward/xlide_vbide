import {
  componentAt,
  folderAt,
  previousAncestorTreeItem,
  procedureAt,
  projectAt,
  projectOf,
  typeGroupAt,
  type ExplorerHandlers,
  type TypeGroupId,
} from "./model.js";
import type { ExplorerPowerQuerySection } from "./powerQuery.js";

export interface ExplorerEventContext {
  root: HTMLElement;
  handlers: ExplorerHandlers;
  pq: ExplorerPowerQuerySection;
  beginPointerPress(onScrollbar: boolean): void;
  endPointerPressForClick(): void;
  isProjectLocked(project: string): boolean;
  isProjectExpanded(project: string): boolean;
  isFiltered(): boolean;
  setProjectExpandedState(project: string, open: boolean): void;
  toggleModule(name: string, project?: string): void;
  toggleFolder(project: string, path: string): void;
  toggleTypeGroup(project: string, group: TypeGroupId): void;
  openDesigner(module: string, project?: string): void;
  openProcedure(module: string, line: number, project?: string): void;
  selectAndOpenModule(name: string, project?: string): void;
  selectModuleForContext(name: string, kind: number, x: number, y: number, project?: string): void;
  render(force?: boolean): void;
}

/**
 * Binds all delegated DOM listeners (pointerdown/drag, click, dblclick, keydown, contextmenu)
 * on the explorer tree root.
 */
export function bindExplorerEvents(ctx: ExplorerEventContext): void {
  const { root, handlers, pq } = ctx;

  /** True from a row drag until the click it would otherwise become has been swallowed. */
  let dragConsumedClick = false;

  // A row can be DRAGGED to the editor: a module row opens where it lands, a procedure row
  // opens and goes to its line. The press only becomes a drag past the movement threshold,
  // so ordinary clicks are untouched; when it does, the click it would still produce is
  // swallowed below, or the gesture would also unfold the accordion on its way out.
  root.addEventListener("pointerdown", (event) => {
    if (event.button !== 0) {
      return;
    }

    // EVERY fresh press starts with a clean slate. Clearing it deterministically at the start
    // of the gesture avoids timer races when a drag ends outside the tree.
    dragConsumedClick = false;

    // Skip native scrollbar drags on root (which may not fire pointerup in WebView2).
    const onScrollbar =
      event.target === root ||
      event.offsetX > root.clientWidth ||
      event.offsetY > root.clientHeight;
    ctx.beginPointerPress(onScrollbar);

    const target = event.target as HTMLElement;
    if (
      target.closest(
        "[data-toggle], [data-add-project], [data-pq-root], [data-pq-group], [data-pq-toggle], [data-pq-modal], [data-pq-add]",
      )
    ) {
      return;
    }

    const pqStepRow = target.closest<HTMLElement>("[data-pq-step]");
    if (pqStepRow?.dataset.pqStep && pqStepRow.dataset.pqProject) {
      const line = Number(pqStepRow.dataset.pqStepLine ?? "1");
      const stepName = pqStepRow.querySelector(".tree-proc-name")?.textContent?.trim();
      handlers.dragRow(
        {
          module: pqStepRow.dataset.pqStep,
          project: pqStepRow.dataset.pqProject,
          line: Number.isFinite(line) ? line : 1,
          ...(stepName ? { member: stepName } : {}),
          face: "pq",
        },
        event,
        () => {
          dragConsumedClick = true;
        },
      );
      return;
    }

    const pqQueryRow = target.closest<HTMLElement>("[data-pq-query]");
    if (pqQueryRow?.dataset.pqQuery && pqQueryRow.dataset.pqProject) {
      handlers.dragRow(
        {
          module: pqQueryRow.dataset.pqQuery,
          project: pqQueryRow.dataset.pqProject,
          face: "pq",
        },
        event,
        () => {
          dragConsumedClick = true;
        },
      );
      return;
    }

    const procedure = procedureAt(event);
    const spelled = (target.closest("[data-proc-module]")?.textContent ?? "").trim();
    const compRow = procedure ? null : target.closest<HTMLElement>("[data-component]");
    const component = compRow?.dataset.component ?? null;
    const compKind = compRow?.dataset.kind ? Number(compRow.dataset.kind) : undefined;
    const project = projectOf(event);
    const payload = procedure
      ? { ...procedure, ...(spelled ? { member: spelled } : {}) }
      : component
        ? {
            module: component,
            ...(project ? { project } : {}),
            ...(compKind !== undefined && Number.isFinite(compKind) ? { kind: compKind } : {}),
          }
        : null;

    if (payload) {
      handlers.dragRow(payload, event, () => {
        dragConsumedClick = true;
      });
      return;
    }

    const projHeader = target.closest<HTMLElement>("[data-project]");
    const projName = projHeader?.dataset.project ?? null;
    if (projName && !ctx.isProjectLocked(projName) && handlers.dragProject) {
      handlers.dragProject(projName, event, () => {
        dragConsumedClick = true;
      });
    }
  });

  // One listener for the whole tree. The tree is rebuilt whenever the project changes, and
  // per-item listeners would have to be torn down with it.
  root.addEventListener("click", (event) => {
    // The click has arrived, so subsequent renders inside this handler may update the DOM immediately.
    ctx.endPointerPressForClick();

    // A click that was really the tail of a drag has already had its effect at the drop.
    if (dragConsumedClick) {
      dragConsumedClick = false;
      return;
    }

    // The chevron toggles and does nothing else, so unfolding is never also an open.
    const toggle = (event.target as HTMLElement).closest("[data-toggle]") as HTMLElement | null;
    if (toggle?.dataset.toggle) {
      ctx.toggleModule(toggle.dataset.toggle, toggle.dataset.inProject);
      return;
    }

    // Before the row itself: the plus sits INSIDE the project row, so without this the same
    // click would also toggle the project open or shut underneath the menu it just opened.
    const add = (event.target as HTMLElement).closest("[data-add-project]") as HTMLElement | null;
    if (add?.dataset.addProject) {
      const box = add.getBoundingClientRect();
      handlers.projectAdd(add.dataset.addProject, Math.round(box.left), Math.round(box.bottom));
      return;
    }

    // Power Query tree interactions (add button, modal button, step chevron, step row, query row, group, section).
    const pqAdd = (event.target as HTMLElement).closest("[data-pq-add]") as HTMLElement | null;
    if (pqAdd?.dataset.pqAdd) {
      pq.actionHandlers?.newQuery(pqAdd.dataset.pqAdd);
      return;
    }
    const pqModal = (event.target as HTMLElement).closest("[data-pq-modal]") as HTMLElement | null;
    if (pqModal?.dataset.pqModal) {
      pq.actionHandlers?.openModal(
        pqModal.dataset.pqModal,
        pqModal.dataset.pqModalQuery || undefined,
      );
      return;
    }
    const pqToggle = (event.target as HTMLElement).closest(
      "[data-pq-toggle]",
    ) as HTMLElement | null;
    if (pqToggle?.dataset.pqToggle && pqToggle.dataset.pqProject) {
      pq.toggleQuery(pqToggle.dataset.pqProject, pqToggle.dataset.pqToggle);
      ctx.render();
      return;
    }
    const pqStep = (event.target as HTMLElement).closest("[data-pq-step]") as HTMLElement | null;
    if (pqStep?.dataset.pqStep && pqStep.dataset.pqProject) {
      const line = Number(pqStep.dataset.pqStepLine ?? "1");
      pq.actionHandlers?.openCode(
        pqStep.dataset.pqProject,
        pqStep.dataset.pqStep,
        Number.isFinite(line) ? line : 1,
      );
      return;
    }
    const pqQuery = (event.target as HTMLElement).closest("[data-pq-query]") as HTMLElement | null;
    if (pqQuery?.dataset.pqQuery && pqQuery.dataset.pqProject) {
      const proj = pqQuery.dataset.pqProject;
      const name = pqQuery.dataset.pqQuery;
      pq.activateQueryRow(proj, name);
      ctx.render();
      pq.actionHandlers?.openCode(proj, name);
      return;
    }
    const pqGroup = (event.target as HTMLElement).closest("[data-pq-group]") as HTMLElement | null;
    if (pqGroup?.dataset.pqGroup && pqGroup.dataset.pqProject) {
      pq.toggleGroup(pqGroup.dataset.pqProject, pqGroup.dataset.pqGroup);
      ctx.render();
      return;
    }
    const pqRoot = (event.target as HTMLElement).closest("[data-pq-root]") as HTMLElement | null;
    if (pqRoot?.dataset.pqRoot) {
      pq.toggleSection(pqRoot.dataset.pqRoot);
      ctx.render();
      return;
    }

    // Before the procedure test, because a designer row is not one and both are children of
    // the same component.
    const designer = (event.target as HTMLElement).closest(
      "[data-designer-module]",
    ) as HTMLElement | null;
    if (designer?.dataset.designerModule) {
      ctx.openDesigner(designer.dataset.designerModule, designer.dataset.designerProject);
      return;
    }

    const procedure = procedureAt(event);
    if (procedure) {
      ctx.openProcedure(procedure.module, procedure.line, procedure.project);
      return;
    }

    // A single click selects AND opens.
    const name = componentAt(event);
    if (name) {
      ctx.selectAndOpenModule(name, projectOf(event));
      return;
    }

    // A folder row folds and unfolds, and nothing else: there is nothing to open.
    const folder = folderAt(event);
    if (folder) {
      ctx.toggleFolder(folder.project, folder.path);
      return;
    }

    // A Type view bucket row folds and unfolds like a folder (forced open while filtering).
    const typeGroup = typeGroupAt(event);
    if (typeGroup) {
      if (!ctx.isFiltered()) {
        ctx.toggleTypeGroup(typeGroup.project, typeGroup.group);
      }
      return;
    }

    const project = projectAt(event);
    if (project) {
      if (ctx.isProjectLocked(project)) {
        handlers.unlockProject(project);
        return;
      }
      // Projects are forced open while filtering; ignore header clicks so hidden state isn't mutated (#562).
      if (ctx.isFiltered()) {
        return;
      }
      ctx.setProjectExpandedState(project, !ctx.isProjectExpanded(project));
      ctx.render();
    }
  });

  root.addEventListener("dblclick", (event) => {
    if ((event.target as HTMLElement).closest("[data-toggle]")) {
      return;
    }
    const name = componentAt(event);
    if (name) {
      handlers.open(name, projectOf(event));
    }
  });

  root.addEventListener("keydown", (event) => {
    if (event.key === "Escape") {
      event.preventDefault();
      handlers.focusEditor?.();
      return;
    }
    const row = (event.target as HTMLElement).closest<HTMLElement>('[role="treeitem"]');
    if (!row || !root.contains(row)) {
      return;
    }

    if (
      event.key === "ArrowDown" ||
      event.key === "ArrowUp" ||
      event.key === "Home" ||
      event.key === "End"
    ) {
      const items = [...root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
      const idx = items.indexOf(row);
      if (idx >= 0 && items.length > 0) {
        event.preventDefault();
        const next =
          event.key === "Home"
            ? items[0]
            : event.key === "End"
              ? items[items.length - 1]
              : event.key === "ArrowDown"
                ? items[Math.min(items.length - 1, idx + 1)]
                : items[Math.max(0, idx - 1)];
        next?.focus();
      }
      return;
    }

    if (event.key === "ArrowRight") {
      if (row.classList.contains("tree-project") && row.dataset.project) {
        event.preventDefault();
        const project = row.dataset.project;
        if (ctx.isProjectLocked(project)) {
          handlers.unlockProject(project);
          return;
        }
        if (!ctx.isProjectExpanded(project)) {
          ctx.setProjectExpandedState(project, true);
          ctx.render();
          root.querySelector<HTMLElement>(`[data-project="${CSS.escape(project)}"]`)?.focus();
        } else {
          const items = [...root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
          const idx = items.indexOf(row);
          items[idx + 1]?.focus();
        }
        return;
      }
      if (row.classList.contains("tree-pq-root") && row.dataset.pqRoot) {
        event.preventDefault();
        const proj = row.dataset.pqRoot;
        if (row.getAttribute("aria-expanded") !== "true") {
          pq.setSectionExpanded(proj, true);
          ctx.render(true);
          root.querySelector<HTMLElement>(`[data-pq-root="${CSS.escape(proj)}"]`)?.focus();
        } else {
          const items = [...root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
          const idx = items.indexOf(row);
          const next = items[idx + 1];
          if (
            next &&
            Number(next.getAttribute("aria-level")) > Number(row.getAttribute("aria-level"))
          ) {
            next.focus();
          }
        }
        return;
      }
      if (row.classList.contains("tree-pq-group") && row.dataset.pqGroup && row.dataset.pqProject) {
        event.preventDefault();
        const gid = row.dataset.pqGroup;
        const proj = row.dataset.pqProject;
        if (row.getAttribute("aria-expanded") !== "true") {
          pq.setGroupExpanded(proj, gid, true);
          ctx.render(true);
          root
            .querySelector<HTMLElement>(
              `[data-pq-group="${CSS.escape(gid)}"][data-pq-project="${CSS.escape(proj)}"]`,
            )
            ?.focus();
        } else {
          const items = [...root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
          const idx = items.indexOf(row);
          const next = items[idx + 1];
          if (
            next &&
            Number(next.getAttribute("aria-level")) > Number(row.getAttribute("aria-level"))
          ) {
            next.focus();
          }
        }
        return;
      }
      if (row.classList.contains("tree-pq-item") && row.dataset.pqQuery && row.dataset.pqProject) {
        event.preventDefault();
        const qName = row.dataset.pqQuery;
        const proj = row.dataset.pqProject;
        if (row.getAttribute("aria-expanded") === "false") {
          pq.setQueryExpanded(proj, qName, true);
          ctx.render();
          root
            .querySelector<HTMLElement>(
              `[data-pq-query="${CSS.escape(qName)}"][data-pq-project="${CSS.escape(proj)}"]`,
            )
            ?.focus();
        } else if (row.getAttribute("aria-expanded") === "true") {
          const items = [...root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
          const idx = items.indexOf(row);
          items[idx + 1]?.focus();
        }
        return;
      }
      if (
        row.classList.contains("tree-folder") &&
        row.dataset.folder !== undefined &&
        row.dataset.folderProject
      ) {
        event.preventDefault();
        const { folder, folderProject } = row.dataset;
        if (row.getAttribute("aria-expanded") !== "true") {
          ctx.toggleFolder(folderProject, folder);
          root
            .querySelector<HTMLElement>(
              `[data-folder-project="${CSS.escape(folderProject)}"][data-folder="${CSS.escape(folder)}"]`,
            )
            ?.focus();
        } else {
          const items = [...root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
          const idx = items.indexOf(row);
          items[idx + 1]?.focus();
        }
        return;
      }
      if (row.dataset.typeGroup && row.dataset.typeGroupProject) {
        event.preventDefault();
        const { typeGroup, typeGroupProject } = row.dataset;
        if (row.getAttribute("aria-expanded") !== "true" && !ctx.isFiltered()) {
          ctx.toggleTypeGroup(typeGroupProject, typeGroup as TypeGroupId);
          root
            .querySelector<HTMLElement>(
              `[data-type-group-project="${CSS.escape(typeGroupProject)}"][data-type-group="${CSS.escape(typeGroup)}"]`,
            )
            ?.focus();
        } else {
          const items = [...root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
          const idx = items.indexOf(row);
          items[idx + 1]?.focus();
        }
        return;
      }
      const compName = row.dataset.component;
      if (compName && !row.classList.contains("tree-proc")) {
        event.preventDefault();
        const proj = row.dataset.inProject;
        if (row.getAttribute("aria-expanded") !== "true") {
          ctx.toggleModule(compName, proj);
          const projSel = proj ? `[data-in-project="${CSS.escape(proj)}"]` : "";
          root
            .querySelector<HTMLElement>(`[data-component="${CSS.escape(compName)}"]${projSel}`)
            ?.focus();
        } else {
          const items = [...root.querySelectorAll<HTMLElement>('[role="treeitem"]')];
          const idx = items.indexOf(row);
          items[idx + 1]?.focus();
        }
        return;
      }
      return;
    }

    if (event.key === "ArrowLeft") {
      if (row.classList.contains("tree-project") && row.dataset.project) {
        if (ctx.isProjectExpanded(row.dataset.project)) {
          event.preventDefault();
          const project = row.dataset.project;
          ctx.setProjectExpandedState(project, false);
          ctx.render();
          root.querySelector<HTMLElement>(`[data-project="${CSS.escape(project)}"]`)?.focus();
        }
        return;
      }
      if (row.classList.contains("tree-pq-root") && row.dataset.pqRoot) {
        event.preventDefault();
        if (row.getAttribute("aria-expanded") === "true") {
          const proj = row.dataset.pqRoot;
          pq.setSectionExpanded(proj, false);
          ctx.render(true);
          root.querySelector<HTMLElement>(`[data-pq-root="${CSS.escape(proj)}"]`)?.focus();
        } else {
          previousAncestorTreeItem(root, row)?.focus();
        }
        return;
      }
      if (row.classList.contains("tree-pq-group") && row.dataset.pqGroup && row.dataset.pqProject) {
        event.preventDefault();
        const gid = row.dataset.pqGroup;
        const proj = row.dataset.pqProject;
        if (row.getAttribute("aria-expanded") === "true") {
          pq.setGroupExpanded(proj, gid, false);
          ctx.render(true);
          root
            .querySelector<HTMLElement>(
              `[data-pq-group="${CSS.escape(gid)}"][data-pq-project="${CSS.escape(proj)}"]`,
            )
            ?.focus();
        } else {
          previousAncestorTreeItem(root, row)?.focus();
        }
        return;
      }
      if (row.classList.contains("tree-pq-step") && row.dataset.pqStep && row.dataset.pqProject) {
        event.preventDefault();
        const qName = row.dataset.pqStep;
        const proj = row.dataset.pqProject;
        root
          .querySelector<HTMLElement>(
            `[data-pq-query="${CSS.escape(qName)}"][data-pq-project="${CSS.escape(proj)}"]`,
          )
          ?.focus();
        return;
      }
      if (row.classList.contains("tree-pq-item") && row.dataset.pqQuery && row.dataset.pqProject) {
        event.preventDefault();
        const qName = row.dataset.pqQuery;
        const proj = row.dataset.pqProject;
        if (row.getAttribute("aria-expanded") === "true") {
          pq.setQueryExpanded(proj, qName, false);
          ctx.render();
          root
            .querySelector<HTMLElement>(
              `[data-pq-query="${CSS.escape(qName)}"][data-pq-project="${CSS.escape(proj)}"]`,
            )
            ?.focus();
        } else {
          const parent = previousAncestorTreeItem(root, row);
          parent?.focus();
        }
        return;
      }
      if (
        row.classList.contains("tree-folder") &&
        row.dataset.folder !== undefined &&
        row.dataset.folderProject
      ) {
        event.preventDefault();
        const { folder, folderProject } = row.dataset;
        if (row.getAttribute("aria-expanded") === "true") {
          ctx.toggleFolder(folderProject, folder);
          root
            .querySelector<HTMLElement>(
              `[data-folder-project="${CSS.escape(folderProject)}"][data-folder="${CSS.escape(folder)}"]`,
            )
            ?.focus();
        } else {
          previousAncestorTreeItem(root, row)?.focus();
        }
        return;
      }
      if (row.dataset.typeGroup && row.dataset.typeGroupProject) {
        event.preventDefault();
        const { typeGroup, typeGroupProject } = row.dataset;
        if (row.getAttribute("aria-expanded") === "true" && !ctx.isFiltered()) {
          ctx.toggleTypeGroup(typeGroupProject, typeGroup as TypeGroupId);
          root
            .querySelector<HTMLElement>(
              `[data-type-group-project="${CSS.escape(typeGroupProject)}"][data-type-group="${CSS.escape(typeGroup)}"]`,
            )
            ?.focus();
        } else {
          previousAncestorTreeItem(root, row)?.focus();
        }
        return;
      }
      const parentMod = row.dataset.procModule ?? row.dataset.designerModule;
      if (row.classList.contains("tree-proc") && parentMod) {
        event.preventDefault();
        const proj = row.dataset.procProject ?? row.dataset.designerProject;
        const projSel = proj ? `[data-in-project="${CSS.escape(proj)}"]` : "";
        root
          .querySelector<HTMLElement>(`[data-component="${CSS.escape(parentMod)}"]${projSel}`)
          ?.focus();
        return;
      }
      const compName = row.dataset.component;
      if (compName) {
        event.preventDefault();
        if (row.getAttribute("aria-expanded") === "true") {
          const proj = row.dataset.inProject;
          ctx.toggleModule(compName, proj);
          const projSel = proj ? `[data-in-project="${CSS.escape(proj)}"]` : "";
          root
            .querySelector<HTMLElement>(`[data-component="${CSS.escape(compName)}"]${projSel}`)
            ?.focus();
        } else {
          previousAncestorTreeItem(root, row)?.focus();
        }
        return;
      }
      return;
    }

    // A button already turns Enter into a click; route through selectAndOpenModule so Enter
    // unfolds procedures consistently even when treeFollowsEditor is off (#562).
    if (event.key === "Enter") {
      const name = componentAt(event);
      if (name) {
        event.preventDefault();
        ctx.selectAndOpenModule(name, projectOf(event));
        return;
      }
    }

    // Enter and Space toggle non-button treeitems.
    if (event.key !== "Enter" && event.key !== " ") {
      return;
    }

    if (
      (event.target as HTMLElement).closest("[data-add-project], [data-pq-modal], [data-pq-add]")
    ) {
      return;
    }

    if (row.classList.contains("tree-pq-root") && row.dataset.pqRoot) {
      event.preventDefault();
      const proj = row.dataset.pqRoot;
      pq.toggleSection(proj);
      ctx.render();
      root.querySelector<HTMLElement>(`[data-pq-root="${CSS.escape(proj)}"]`)?.focus();
      return;
    }

    if (row.classList.contains("tree-pq-group") && row.dataset.pqGroup && row.dataset.pqProject) {
      event.preventDefault();
      const gid = row.dataset.pqGroup;
      const proj = row.dataset.pqProject;
      pq.toggleGroup(proj, gid);
      ctx.render();
      root
        .querySelector<HTMLElement>(
          `[data-pq-group="${CSS.escape(gid)}"][data-pq-project="${CSS.escape(proj)}"]`,
        )
        ?.focus();
      return;
    }

    if (row.classList.contains("tree-pq-item") && row.dataset.pqQuery && row.dataset.pqProject) {
      event.preventDefault();
      const qName = row.dataset.pqQuery;
      const proj = row.dataset.pqProject;
      if (event.key === " ") {
        pq.toggleQuery(proj, qName);
        ctx.render();
        root
          .querySelector<HTMLElement>(
            `[data-pq-query="${CSS.escape(qName)}"][data-pq-project="${CSS.escape(proj)}"]`,
          )
          ?.focus();
      } else {
        pq.actionHandlers?.openCode(proj, qName);
      }
      return;
    }

    if (row.classList.contains("tree-project") && row.dataset.project) {
      event.preventDefault();
      const project = row.dataset.project;
      if (ctx.isProjectLocked(project)) {
        handlers.unlockProject(project);
        return;
      }
      ctx.setProjectExpandedState(project, !ctx.isProjectExpanded(project));
      ctx.render();

      (
        root.querySelector(`[data-project="${CSS.escape(project)}"]`) as HTMLElement | null
      )?.focus();
      return;
    }

    // A folder row is a treeitem the same way, and keeps the keyboard the same way.
    if (
      row.classList.contains("tree-folder") &&
      row.dataset.folder !== undefined &&
      row.dataset.folderProject
    ) {
      event.preventDefault();
      const { folder, folderProject } = row.dataset;
      ctx.toggleFolder(folderProject, folder);
      (
        root.querySelector(
          `[data-folder-project="${CSS.escape(folderProject)}"][data-folder="${CSS.escape(folder)}"]`,
        ) as HTMLElement | null
      )?.focus();
      return;
    }

    if (row.dataset.typeGroup && row.dataset.typeGroupProject) {
      event.preventDefault();
      if (ctx.isFiltered()) {
        return;
      }
      const { typeGroup, typeGroupProject } = row.dataset;
      ctx.toggleTypeGroup(typeGroupProject, typeGroup as TypeGroupId);
      (
        root.querySelector(
          `[data-type-group-project="${CSS.escape(typeGroupProject)}"][data-type-group="${CSS.escape(typeGroup)}"]`,
        ) as HTMLElement | null
      )?.focus();
    }
  });

  root.addEventListener("contextmenu", (event) => {
    const pqQuery = (event.target as HTMLElement).closest("[data-pq-query]") as HTMLElement | null;
    if (pqQuery?.dataset.pqQuery && pqQuery.dataset.pqProject) {
      event.preventDefault();
      pq.actionHandlers?.queryContext(
        pqQuery.dataset.pqProject,
        pqQuery.dataset.pqQuery,
        event.clientX,
        event.clientY,
      );
      return;
    }
    const pqRoot = (event.target as HTMLElement).closest("[data-pq-root]") as HTMLElement | null;
    if (pqRoot?.dataset.pqRoot) {
      event.preventDefault();
      pq.actionHandlers?.sectionContext(pqRoot.dataset.pqRoot, event.clientX, event.clientY);
      return;
    }

    const procRow = (event.target as HTMLElement).closest(
      ".tree-proc[data-proc-name]",
    ) as HTMLElement | null;
    if (procRow?.dataset.procModule && procRow.dataset.procName && handlers.procedureContext) {
      event.preventDefault();
      const line = Number(procRow.dataset.procLine ?? "1");
      handlers.procedureContext(
        procRow.dataset.procModule,
        procRow.dataset.procName,
        Number.isFinite(line) && line > 0 ? line : 1,
        procRow.dataset.procProject ?? null,
        event.clientX,
        event.clientY,
      );
      return;
    }

    const item = (event.target as HTMLElement).closest("[data-component]") as HTMLElement | null;
    if (item?.dataset.component) {
      event.preventDefault();
      ctx.selectModuleForContext(
        item.dataset.component,
        Number(item.dataset.kind ?? "0"),
        event.clientX,
        event.clientY,
        item.dataset.inProject,
      );
      return;
    }

    const project = projectAt(event);
    if (project) {
      event.preventDefault();
      handlers.projectContext(project, event.clientX, event.clientY);
      return;
    }

    if (handlers.emptyContext) {
      event.preventDefault();
      handlers.emptyContext(event.clientX, event.clientY);
    }
  });
}
