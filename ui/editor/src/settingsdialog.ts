/*
 * The settings dialog: a small modal card over the editor, one row per choice, saved the
 * moment a choice changes. There is no OK button because there is nothing to defer - the host
 * writes each change through and echoes it back, and the dialog shows the echo.
 */

import {
  currentSettings, onSettingsApplied, MAX_EDITOR_ZOOM, MAX_UI_FONT_SIZE, MIN_EDITOR_ZOOM, MIN_UI_FONT_SIZE,
  type EditorSettings,
} from "./settings.js";
import { openModal } from "./modal.js";
import { CONTRAST_SYSTEM, PALETTES } from "./palettes.js";

/** The rows, spelled the way the companion editor's own settings describe themselves. */
const OPTIONS = [
  {
    key: "theme" as const,
    kind: "choice" as const,
    label: "Theme",
    description:
      "'Use system' and 'High contrast (use system)' follow Windows' app mode (Settings, "
      + "Personalization, Colors) and change with it. Every other choice keeps one theme whatever "
      + "Windows says. The color themes are dark. The title bar follows too.",
    // In sections (#265): the one choice that moves with Windows stands apart from the ones
    // that hold still, high contrast has the same three in a section of its own, and the color
    // themes are listed after those.
    choices: [
      { value: "system", label: "Use system", group: "Follows Windows" },
      { value: "light", label: "Light", group: "Standard" },
      { value: "dark", label: "Dark", group: "Standard" },
      { value: CONTRAST_SYSTEM, label: "High contrast (use system)", group: "High contrast" },
      ...[...PALETTES].filter((palette) => palette.group === "contrast").reverse().map((palette) => ({
        value: palette.id,
        label: palette.label,
        group: "High contrast",
      })),
      ...PALETTES.filter((palette) => palette.group !== "contrast").map((palette) => ({
        value: palette.id,
        label: palette.label,
        group: palette.group === "pair" ? "Two-color themes" : "Color themes",
      })),
    ],
  },
  {
    key: "blockLayout" as const,
    kind: "choice" as const,
    label: "Smart Enter block layout",
    description:
      "'Comfy' opens spacer lines around the editable body; 'compact' places the body directly above the closer.",
    choices: [
      { value: "comfy", label: "Comfy" },
      { value: "compact", label: "Compact" },
    ],
  },
  {
    key: "continueCommentOnNewline" as const,
    kind: "toggle" as const,
    label: "Continue comments on Enter",
    description:
      "When the line above is a comment, a new line begins with an apostrophe to continue it.",
  },
  {
    key: "mirrorCommentSpacing" as const,
    kind: "toggle" as const,
    label: "Mirror comment spacing",
    description:
      "A continued comment also repeats the spaces after the apostrophe, so the text lines up.",
  },
  {
    key: "insertOptionExplicit" as const,
    kind: "toggle" as const,
    label: "Start new modules with Option Explicit",
    description:
      "Every module xlide creates begins with Option Explicit, the way the editor's own "
      + "Require Variable Declaration option would. Restoring from the change log is never "
      + "affected: a restore brings back exactly what was recorded.",
  },
  {
    key: "treeFollowsEditor" as const,
    kind: "toggle" as const,
    label: "Explorer follows the editor",
    description:
      "The module you are working on unfolds its procedures in the tree, the folders on the way "
      + "to it open while the others fold, and everything folds away when the last tab closes. "
      + "Off leaves the tree exactly as you left it.",
  },
  {
    key: "outlineAutoExpand" as const,
    kind: "toggle" as const,
    label: "Auto-expand active member in Outline",
    description:
      "Moving the caret inside a procedure, Enum, or Type automatically expands that member in "
      + "the Outline pane to show its parameters, locals, or fields, and scrolls it into view. "
      + "Off keeps Outline expansion manual.",
  },
  // NOT HERE: the Explorer's layout and the designer's snapping. Both are settings, and both
  // already have a control where they are used - the pane's own Tree and Folders tabs, and the
  // two snap toggles on the designer's toolbox row. A second control in this dialog is a second
  // place to look and a second place for the two to disagree (the owner, 2026-09-13).
  {
    key: "codeLens" as const,
    kind: "toggle" as const,
    label: "Show lenses above procedures",
    description:
      "Run test and Debug test above each test, and above every procedure a count of the places "
      + "that use it, which opens the list when clicked. When off, nothing is drawn and no counts "
      + "are worked out.",
  },
  {
    key: "minimap" as const,
    kind: "toggle" as const,
    label: "Show the minimap",
    description:
      "The outline of the whole module at the right of each code editor, with the part on screen "
      + "marked. Applies to every editor group. Toggle Minimap in the command palette (F1) "
      + "switches it from the editor.",
  },
  {
    key: "vimMode" as const,
    kind: "toggle" as const,
    label: "Vim mode",
    description:
      "Vim's modes and keys in the code editors, with the mode shown in the status bar. Ctrl "
      + "shortcuts and the function keys keep their usual meaning.",
    detail:
      "Normal, insert, visual and replace modes, with Vim's motions, operators, text objects, "
      + "counts, registers, marks, macros, / search and : commands.\n\n"
      + ":w saves the project and :q closes the tab. u is the editor's own Undo.\n\n"
      + "Ctrl shortcuts stay as they are, so Ctrl+C copies and Ctrl+V pastes. The exceptions: "
      + "Ctrl+[ is Escape, Ctrl+Q starts a block selection, and Ctrl+D and Ctrl+U scroll half a "
      + "page. Redo is :redo or Ctrl+Shift+Z, because Ctrl+R opens the Project Explorer.\n\n"
      + "Yank and put use Vim's own registers. Ctrl+C and Ctrl+V use the Windows clipboard.",
  },
  {
    key: "applyAttributesOnSave" as const,
    kind: "toggle" as const,
    label: "Apply annotations to attributes on save",
    description:
      "Saving the file first writes each module's '@PredeclaredId, '@Description and the other "
      + "attribute annotations into the attributes the code pane cannot show; importing a module does "
      + "the same. When off, a mismatch stays in the Problems pane with its quick fix.",
  },
  {
    key: "updateCheckOnStart" as const,
    kind: "toggle" as const,
    label: "Check for updates when the editor opens",
    description:
      "Asks GitHub for the newest release once per Office session and offers it when it is newer "
      + "than this build. Off by default: this build's repository (gabey9/xlide) "
      + "publishes no releases yet. Check for updates under Settings on the toolbar still checks.",
  },
  // There is no "indent with tabs" here, and there cannot be a working one: VBA's code store
  // will not hold a tab, and expands any it is handed. Indentation is this many spaces, and
  // Backspace in a line's leading whitespace takes back a whole level of them.
  {
    key: "editorZoom" as const,
    kind: "number" as const,
    label: "Editor zoom",
    description:
      "The size of the code text, as a percentage. Applies to the code editors and the form "
      + "designer's markup. Ctrl+mouse wheel, Ctrl+= and Ctrl+- change it from the editor, Ctrl+0 "
      + "returns to 100, and the status bar shows it.",
    min: MIN_EDITOR_ZOOM,
    max: MAX_EDITOR_ZOOM,
  },
  {
    key: "uiFontSize" as const,
    kind: "number" as const,
    label: "Interface text size",
    description:
      "The size of the text everywhere that is not the code, in pixels: the Project Explorer, the "
      + "panes, the menus, the tabs, the dialogs and the Object Browser. Rows, icons and spacing "
      + "scale with it. The code keeps its own size, which is Editor zoom.",
    min: MIN_UI_FONT_SIZE,
    max: MAX_UI_FONT_SIZE,
  },
  {
    key: "formatIndentSize" as const,
    kind: "number" as const,
    label: "Indent size",
    description: "One indent level, in spaces. Used by typing, by smart Enter, by Backspace, and by formatting.",
    min: 1,
    max: 8,
  },
  {
    key: "designerGridSize" as const,
    kind: "number" as const,
    label: "Grid size",
    description: "The designer's grid spacing, in points.",
    min: 2,
    max: 24,
  },
  {
    key: "syncEngine" as const,
    kind: "choice" as const,
    // Short enough to stay on ONE line beside its 'i'. The longer version wrapped, which put the
    // symbol next to half a heading and left it looking like it belonged to nothing.
    label: "Import and export",
    description: "Which engine plans the import and export. Both let you review the changes first.",
    /*
     * THE LONG ONE GOES BEHIND THE 'i'. At 623 characters it was four times the next longest
     * description in this list and made its row taller than the other six put together, so the
     * settings a developer came to change were pushed off the screen by an explanation of one they
     * probably will not (2026-08-09).
     *
     * AND IT WAS WRITTEN FROM THE INSIDE. "Which code works out the plan", "what counts as a
     * change", the engine as a thing the reader is assumed to know about: all true, none of it a
     * sentence anyone reading a settings dialog is asking for. What they want to know is whether
     * this matters to them and what happens if they pick wrong, and the honest answer to both is
     * "hardly, and nothing" - so that is what it says now, in that order, ending with permission
     * to leave it alone.
     */
    detail:
      "Both do the same job, and both let you check the changes before anything is written.\n\n"
      + "Shared with xlide for VS Code: this add-in and the VS Code extension behave identically, "
      + "so the same folder works the same way in both. Needs xlide's engine running.\n\n"
      + "Built into the add-in: works even if the engine stops.\n\n"
      + "Not sure? Leave it as it is.",
    choices: [
      { value: "xlide", label: "Shared with xlide for VS Code" },
      { value: "builtIn", label: "Built into the add-in" },
    ],
  },
];

/**
 * The panes the Panes menu shows and hides. Supplied by the shell, because pane visibility is
 * page-local arrangement rather than a setting the host persists - it lives with the dock
 * layout, and this is the route back for a pane that was closed with its X.
 */
export interface PaneVisibilityControl {
  list(): { name: string; title: string; open: boolean; permanent: boolean }[];
  setOpen(name: string, open: boolean): void;
  /**
   * Moves a pane to a dock side, through the method a real drop calls.
   *
   * Here rather than on a docking-specific type because this is already the object handed to
   * everything that drives panes from outside the docks themselves.
   */
  moveTo(name: string, side: "left" | "right" | "top" | "bottom"): boolean;
}

/** Closes the Panes menu that is open, listeners and all; null while none is. */
let closePanesMenu: (() => void) | null = null;

/**
 * The Panes menu: one checkable row per pane, dropped under its toolbar button. Its own
 * menu rather than a settings section (developer, 2026-08-06) - showing and hiding a pane
 * is a thing done while working, not a preference visited once.
 */
export function openPanesMenu(panes: PaneVisibilityControl, anchor: HTMLElement): void {
  // The button is a toggle. Closing goes through the menu's own dismiss: taking the element
  // off the page by hand left its two document listeners standing, and the next Escape
  // anywhere - a dialog's, the suggest list's - was swallowed by a menu that was not there.
  if (closePanesMenu !== null) {
    closePanesMenu();
    return;
  }

  const menu = document.createElement("div");
  menu.id = "panes-menu";
  // The surface's own dropdown chrome, so this menu is the menus the developer already knows.
  menu.className = "menu-dropdown";
  menu.setAttribute("role", "menu");
  menu.setAttribute("aria-label", "Panes");

  const dismiss = (): void => {
    menu.remove();
    document.removeEventListener("pointerdown", onPointerDown, true);
    document.removeEventListener("keydown", onKey, true);
    window.removeEventListener("blur", dismiss);
    window.removeEventListener("resize", dismiss);
    closePanesMenu = null;
  };

  const onPointerDown = (event: PointerEvent): void => {
    if (!menu.contains(event.target as Node) && !anchor.contains(event.target as Node)) {
      dismiss();
    }
  };

  const onKey = (event: KeyboardEvent): void => {
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      dismiss();
      // Back to the button that opened it, where the keyboard was before the menu.
      anchor.focus();
      return;
    }

    if (event.key === "ArrowDown" || event.key === "ArrowUp" || event.key === "Home" || event.key === "End") {
      const enabled = [...menu.querySelectorAll<HTMLButtonElement>("button:not([disabled])")];
      if (enabled.length === 0) return;
      event.preventDefault();
      event.stopPropagation();
      const idx = enabled.indexOf(document.activeElement as HTMLButtonElement);
      let next = 0;
      if (event.key === "Home") {
        next = 0;
      } else if (event.key === "End") {
        next = enabled.length - 1;
      } else if (event.key === "ArrowDown") {
        next = idx < 0 ? 0 : (idx + 1) % enabled.length;
      } else {
        next = idx <= 0 ? enabled.length - 1 : idx - 1;
      }
      enabled[next]!.focus();
    }
  };

  const draw = (): void => {
    // The rows are rebuilt, so the one that had the focus is found again by its pane.
    const held = menu.contains(document.activeElement)
      ? (document.activeElement as HTMLElement).dataset.pane ?? null
      : null;
    menu.replaceChildren();

    for (const pane of panes.list()) {
      const item = document.createElement("button");
      item.type = "button";
      item.className = "menu-item panes-menu-item" + (pane.permanent ? " disabled" : "");
      item.setAttribute("role", "menuitemcheckbox");
      item.setAttribute("aria-checked", String(pane.open));
      item.disabled = pane.permanent;
      item.dataset.pane = pane.name;

      const tick = document.createElement("span");
      tick.className = "panes-menu-tick codicon" + (pane.open ? " codicon-check" : "");
      tick.setAttribute("aria-hidden", "true");

      const label = document.createElement("span");
      label.className = "menu-caption";
      label.textContent = pane.permanent ? `${pane.title} (always shown)` : pane.title;

      item.append(tick, label);
      item.addEventListener("click", () => {
        panes.setOpen(pane.name, !pane.open);
        draw();
      });

      menu.appendChild(item);
      if (held !== null && pane.name === held) {
        item.focus();
      }
    }
  };

  draw();
  document.body.appendChild(menu);

  // Under its button, pulled back on-screen when the button sits near the right edge.
  const box = anchor.getBoundingClientRect();
  const width = menu.offsetWidth;
  menu.style.left = `${Math.max(4, Math.min(box.left, window.innerWidth - width - 4))}px`;
  menu.style.top = `${box.bottom + 2}px`;

  document.addEventListener("pointerdown", onPointerDown, true);
  document.addEventListener("keydown", onKey, true);
  window.addEventListener("blur", dismiss);
  window.addEventListener("resize", dismiss);
  closePanesMenu = dismiss;
  menu.querySelector<HTMLButtonElement>("button:not([disabled])")?.focus();
}

/**
 * Opens the dialog. One at a time: opening while open focuses the one that exists. Every
 * change posts its one setting through `update`; the card re-reads its state whenever the
 * host echoes.
 */
export function openSettingsDialog(
  update: <K extends keyof EditorSettings>(key: K, value: EditorSettings[K]) => void,
  closed: () => void,
): void {
  if (document.getElementById("settings-backdrop")) {
    (document.querySelector("#settings-card select, #settings-card input") as HTMLElement | null)?.focus();
    return;
  }

  // The listener is unhooked in `closed`, which the modal runs however the card goes - the
  // close button, Escape, or the backdrop.
  let stopListening = (): void => {};

  const { card, dismiss } = openModal({
    backdropId: "settings-backdrop",
    cardId: "settings-card",
    label: "Settings",
    closed: () => {
      stopListening();
      closed();
    },
  });

  const head = document.createElement("div");
  head.id = "settings-head";
  head.className = "modal-head";

  const title = document.createElement("span");
  title.textContent = "Settings";

  const close = document.createElement("button");
  close.type = "button";
  close.id = "settings-close";
  close.title = "Close (Esc)";
  close.setAttribute("aria-label", "Close settings");
  close.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';

  head.append(title, close);
  card.appendChild(head);

  const filterRow = document.createElement("div");
  filterRow.className = "settings-filter-row";
  const filterInput = document.createElement("input");
  filterInput.id = "settings-filter";
  filterInput.type = "search";
  filterInput.className = "settings-filter-input";
  filterInput.placeholder = "Filter settings...";
  filterInput.dataset.escapeClear = "true";
  filterInput.setAttribute("aria-label", "Filter settings");
  filterRow.appendChild(filterInput);
  card.appendChild(filterRow);

  const refreshers: (() => void)[] = [];
  const optionRows: { row: HTMLElement; text: string }[] = [];

  for (const option of OPTIONS) {
    const row = document.createElement("div");
    row.className = "settings-row";
    optionRows.push({ row, text: `${option.label} ${option.description}`.toLowerCase() });

    const text = document.createElement("div");
    text.className = "settings-text";

    const label = document.createElement("label");
    label.className = "settings-label";
    label.textContent = option.label;
    label.htmlFor = `setting-${option.key}`;

    const description = document.createElement("div");
    description.className = "settings-description";
    description.textContent = option.description;

    text.append(label, description);

    // MORE THAN A LINE OF EXPLANATION GOES BEHIND AN 'i' BESIDE THE LABEL.
    //
    // On hover AND on focus, because a tooltip a keyboard cannot reach is a tooltip half the
    // people using this cannot read. It is a real button for the same reason: focusable, on the
    // tab order, and answering Enter and Space without any of that being written here.
    //
    // The text stays in the DOM either way and the control points at it with aria-describedby, so
    // a screen reader announces the explanation with the setting whether or not anything is
    // hovering. Hiding it visually is a visual decision, and it should not be a semantic one.
    let detailId: string | null = null;
    if ("detail" in option && typeof option.detail === "string") {
      detailId = `setting-${option.key}-detail`;

      const more = document.createElement("button");
      more.type = "button";
      more.className = "settings-more";

      // The circle is an inner span so the BUTTON can be the 24px target the pointer needs while
      // the ink stays the 16px this dialog's type size wants. Marked hidden from the accessibility
      // tree: a letter i read out beside the label is noise, and aria-label below is the name.
      const glyph = document.createElement("span");
      glyph.setAttribute("aria-hidden", "true");
      glyph.textContent = "i";
      more.appendChild(glyph);

      more.setAttribute("aria-label", `About ${option.label}`);
      more.setAttribute("aria-expanded", "false");
      more.setAttribute("aria-controls", detailId);
      // Tells the dialog's own Escape to stand down while this is open: see modal.ts.
      more.dataset.escapeFirst = "true";

      const detail = document.createElement("div");
      detail.className = "settings-detail";
      detail.id = detailId;
      detail.setAttribute("role", "tooltip");
      detail.textContent = option.detail;

      const show = (open: boolean): void => {
        more.setAttribute("aria-expanded", String(open));
        detail.classList.remove("above");
        detail.classList.toggle("shown", open);

        // ABOVE THE 'i' WHEN THERE IS NO ROOM BELOW IT.
        //
        // This row is the last in the list, so its tooltip opens into whatever is under the
        // dialog, and the editor window on a real machine is not always tall: 640x409 on the
        // developer's own. Measured after showing rather than guessed from the row's position,
        // because the height depends on how the words wrap at this width.
        const limitBottom = Math.min(window.innerHeight, card.getBoundingClientRect().bottom) - 8;
        if (open && detail.getBoundingClientRect().bottom > limitBottom) {
          detail.classList.add("above");
        }
      };

      more.addEventListener("pointerenter", () => show(true));
      more.addEventListener("focus", () => show(true));
      more.addEventListener("blur", () => show(false));
      more.addEventListener("click", () => show(more.getAttribute("aria-expanded") !== "true"));

      // Left open while the pointer is on the tooltip itself, so text long enough to want reading
      // twice can be. Leaving either one closes it.
      const leave = (event: PointerEvent): void => {
        const to = event.relatedTarget;
        if (!(to instanceof Node) || (!more.contains(to) && !detail.contains(to))) {
          if (document.activeElement !== more) { show(false); }
        }
      };

      more.addEventListener("pointerleave", leave);
      detail.addEventListener("pointerleave", leave);

      // Escape dismisses it without dismissing the dialog behind it, which is the order a reader
      // expects and the one WCAG asks for.
      more.addEventListener("keydown", (event) => {
        if (event.key === "Escape" && more.getAttribute("aria-expanded") === "true") {
          event.preventDefault();
          event.stopPropagation();
          show(false);
        }
      });

      const beside = document.createElement("span");
      beside.className = "settings-label-row";
      label.replaceWith(beside);
      beside.append(label, more, detail);
    }

    let control: HTMLElement;
    if (option.kind === "choice") {
      const select = document.createElement("select");
      select.id = `setting-${option.key}`;
      // A choice that names a group is listed under it; the groups come in the order their
      // first choice does.
      const groups = new Map<string, HTMLOptGroupElement>();
      for (const choice of option.choices as readonly { value: string; label: string; group?: string }[]) {
        const entry = document.createElement("option");
        entry.value = choice.value;
        entry.textContent = choice.label;

        if (choice.group === undefined) {
          select.appendChild(entry);
          continue;
        }

        let group = groups.get(choice.group);
        if (!group) {
          group = document.createElement("optgroup");
          group.label = choice.group;
          groups.set(choice.group, group);
          select.appendChild(group);
        }

        group.appendChild(entry);
      }

      // BY THE ROW'S OWN KEY, both ways.
      //
      // This wrote to blockLayout and read from blockLayout whatever row it was drawing, which was
      // invisible while blockLayout was the only choice in the list. The second one arrived and
      // showed up empty (its value had been set to "comfy", which is not one of its options) and
      // would have rewritten the block layout when changed (2026-08-09).
      select.addEventListener("change", () => {
        update(option.key, select.value as never);
      });

      refreshers.push(() => {
        select.value = String(currentSettings()[option.key]);
      });
      control = select;
    } else if (option.kind === "number") {
      const field = document.createElement("input");
      field.type = "number";
      field.id = `setting-${option.key}`;
      field.min = String(option.min);
      field.max = String(option.max);
      field.step = "1";

      field.addEventListener("change", () => {
        // An emptied field is not a request for the smallest value. Number("") is 0, which
        // clamped to the minimum: clearing Editor zoom to type a new figure and tabbing away
        // set it to 50%. The field goes back to what the setting holds.
        if (field.value.trim() === "") {
          field.value = String(currentSettings()[option.key]);
          return;
        }

        const asked = Math.round(Number(field.value));
        const legal = Math.min(option.max, Math.max(option.min, Number.isFinite(asked) ? asked : option.min));
        field.value = String(legal);
        update(option.key, legal as never);
      });

      refreshers.push(() => {
        field.value = String(currentSettings()[option.key]);
      });
      control = field;
    } else {
      const toggle = document.createElement("input");
      toggle.type = "checkbox";
      toggle.id = `setting-${option.key}`;

      toggle.addEventListener("change", () => {
        update(option.key, toggle.checked as never);
      });

      refreshers.push(() => {
        toggle.checked = currentSettings()[option.key];
      });
      control = toggle;
    }

    // The explanation belongs to the CONTROL, whether or not anything is hovering: a screen
    // reader should read the setting and what it does in one breath, the way a sighted reader gets
    // both from the row.
    if (detailId !== null) {
      control.setAttribute("aria-describedby", detailId);
    }

    row.append(text, control);
    card.appendChild(row);
  }

  // Ignored projects (#344): a list of project paths or file names excluded from Problems,
  // linting, and the Tests pane. Right-clicking a project in the explorer edits the same list.
  {
    const row = document.createElement("div");
    row.className = "settings-row settings-row-stack";

    const text = document.createElement("div");
    text.className = "settings-text";

    const label = document.createElement("label");
    label.className = "settings-label";
    label.textContent = "Ignored projects";
    label.htmlFor = "setting-ignoredProjects-input";

    const description = document.createElement("div");
    description.className = "settings-description";
    description.textContent = "Projects excluded from linting, Problems, and the Tests pane. Enter a full path or file name (for example FUNCRES.XLAM), or right-click a project in the explorer.";

    text.append(label, description);

    const addRow = document.createElement("div");
    addRow.className = "settings-list-add-row";

    const input = document.createElement("input");
    input.type = "text";
    input.id = "setting-ignoredProjects-input";
    input.className = "settings-list-input";
    input.placeholder = "Full path or file name (e.g. FUNCRES.XLAM)";

    const addButton = document.createElement("button");
    addButton.type = "button";
    addButton.className = "settings-list-add";
    addButton.textContent = "Add";

    const addEntry = (): void => {
      const value = input.value.trim();
      if (value.length === 0) {
        return;
      }
      const existing = currentSettings().ignoredProjects;
      if (!existing.some((entry) => entry.toLowerCase() === value.toLowerCase())) {
        update("ignoredProjects", [...existing, value]);
      }
      input.value = "";
      input.focus();
    };

    addButton.addEventListener("click", addEntry);
    input.addEventListener("keydown", (event) => {
      if (event.key === "Enter") {
        event.preventDefault();
        addEntry();
      }
    });

    addRow.append(input, addButton);

    const list = document.createElement("div");
    list.className = "settings-list";
    list.id = "setting-ignoredProjects-list";

    const renderIgnored = (): void => {
      list.replaceChildren();
      const entries = currentSettings().ignoredProjects;
      if (entries.length === 0) {
        const empty = document.createElement("div");
        empty.className = "settings-list-empty";
        empty.textContent = "No ignored projects.";
        list.appendChild(empty);
        return;
      }

      for (const entry of entries) {
        const item = document.createElement("div");
        item.className = "settings-list-item";

        const caption = document.createElement("span");
        caption.className = "settings-list-value";
        caption.textContent = entry;

        const remove = document.createElement("button");
        remove.type = "button";
        remove.className = "settings-list-remove";
        remove.textContent = "Remove";
        remove.setAttribute("aria-label", `Stop ignoring ${entry}`);
        remove.addEventListener("click", () => {
          const next = currentSettings().ignoredProjects.filter(
            (existing) => existing.toLowerCase() !== entry.toLowerCase(),
          );
          update("ignoredProjects", next);
        });

        item.append(caption, remove);
        list.appendChild(item);
      }
    };

    refreshers.push(renderIgnored);
    row.append(text, addRow, list);
    optionRows.push({ row, text: "ignored projects exclude linting problems tests" });
    card.appendChild(row);
  }

  const emptyFilter = document.createElement("div");
  emptyFilter.className = "settings-list-empty";
  emptyFilter.hidden = true;
  card.appendChild(emptyFilter);

  const applyFilter = (): void => {
    const needle = filterInput.value.trim().toLowerCase();
    let visibleCount = 0;
    for (const entry of optionRows) {
      const hide = needle.length > 0 && !entry.text.includes(needle);
      entry.row.hidden = hide;
      if (!hide) visibleCount++;
    }
    emptyFilter.hidden = visibleCount > 0;
    if (visibleCount === 0) {
      emptyFilter.textContent = `No settings matching "${filterInput.value.trim()}".`;
    }
  };

  filterInput.addEventListener("input", applyFilter);
  filterInput.addEventListener("keydown", (event) => {
    if (event.key === "Escape" && filterInput.value.length > 0) {
      event.preventDefault();
      event.stopPropagation();
      filterInput.value = "";
      applyFilter();
    }
  });

  // NO FOOTER. "Changes are saved as you make them" was a line of chrome under every row saying
  // what the rows already do: a checkbox that takes effect as it is ticked has told the
  // developer that itself (the owner, 2026-09-13).

  const refresh = (): void => refreshers.forEach((apply) => apply());
  refresh();
  stopListening = onSettingsApplied(refresh);

  close.addEventListener("click", dismiss);
  (card.querySelector("select, input") as HTMLElement | null)?.focus();
}
