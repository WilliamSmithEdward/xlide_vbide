/*
 * The settings dialog: a small modal card over the editor, one row per choice, saved the
 * moment a choice changes. There is no OK button because there is nothing to defer: the host
 * writes each change through and echoes it back, and the dialog shows the echo.
 */

import { BADGE_CAPABLE_PANES, DEFAULT_PANE_BADGE_TYPE, PANE_TITLE_KEY } from "./badges.js";
import { codeStylePresetDisplayName } from "./codestyledialog.js";
import { RULES, resolveCodeStyleSettings } from "./codestyle/index.js";
import { dismissPopups, registerPopupDisposer } from "./contextmenu.js";
import "./i18nCatalog.js";
import {
  XLIDE_LANGUAGE_OPTIONS,
  getActiveUiLanguage,
  isImeComposing,
  onDidChangeUiLanguage,
  uiT,
} from "./i18n.js";
import {
  createModalCloseButton,
  focusExistingModal,
  openConfirmModal,
  openModal,
  registerModalBeforeOpen,
} from "./modal.js";
import { positionAnchoredPopup } from "./popupPosition.js";
import { readUiPreference, writeUiPreference } from "./preferences.js";
import {
  currentSettings,
  effectiveToolPaneFontSize,
  onSettingsApplied,
  MAX_EDITOR_ZOOM,
  MAX_TOOL_PANE_FONT_SIZE,
  MAX_UI_FONT_SIZE,
  MIN_EDITOR_ZOOM,
  MIN_TOOL_PANE_FONT_SIZE,
  MIN_UI_FONT_SIZE,
  type EditorSettings,
} from "./settings.js";
import { sf, sfSlot } from "./sf.js";

interface SettingChoiceItem {
  value: string;
  label: string;
  group?: string;
}

type SettingsCategory = "appearance" | "editor" | "explorer" | "badges" | "designer" | "sync";

const SETTINGS_CATEGORIES: readonly { id: SettingsCategory | "all"; labelKey: string }[] = [
  { id: "all", labelKey: "ui.vbide.settings.cat.all" },
  { id: "appearance", labelKey: "ui.vbide.settings.cat.appearance" },
  { id: "editor", labelKey: "ui.vbide.settings.cat.editor" },
  { id: "explorer", labelKey: "ui.vbide.settings.cat.explorer" },
  { id: "badges", labelKey: "ui.vbide.settings.cat.badges" },
  { id: "designer", labelKey: "ui.vbide.settings.cat.designer" },
  { id: "sync", labelKey: "ui.vbide.settings.cat.sync" },
];

type SettingRowDefinition =
  | {
      key:
        | "language"
        | "editorFontFamily"
        | "indentGuideStyle"
        | "wordNavigation"
        | "hoverPopup"
        | "explorerPersonalWorkbookMode"
        | "explorerFolderAutoCollapse"
        | "explorerModuleAutoCollapse"
        | "callStackMode";
      category: SettingsCategory;
      kind: "choice";
      label: string;
      description: string;
      detail?: string;
      choices: readonly SettingChoiceItem[];
      forceLtr?: boolean;
    }
  | {
      key:
        | "treeFollowsEditor"
        | "explorerHideProblemBadges"
        | "editorHideTabProblemBadges"
        | "immediateFreeEditMode"
        | "outlineAutoExpand"
        | "codeLens"
        | "minimap"
        | "highlightOccurrences"
        | "vimMode"
        | "applyAttributesOnSave"
        | "updateCheckOnStart";
      category: SettingsCategory;
      kind: "toggle";
      label: string;
      description: string;
      detail?: string;
      /** True when the UI checkbox reads positively ("Show ...") over a legacy negative boolean key ("hide..."). */
      invert?: boolean;
    }
  | {
      key: "debugInlineValues";
      category: SettingsCategory;
      kind: "prefToggle";
      label: string;
      description: string;
      detail?: string;
    }
  | {
      key: "editorZoom" | "uiFontSize" | "toolPaneFontSize" | "designerGridSize";
      category: SettingsCategory;
      kind: "number";
      label: string;
      description: string;
      min: number;
      max: number;
    };

function buildEditorFontChoices(): SettingChoiceItem[] {
  const settings = currentSettings();
  const installed = settings.installedMonospaceFonts;
  const groupInstalled = uiT("ui.vbide.settings.editorFontFamily.groupInstalled");
  const choices: SettingChoiceItem[] = [
    { value: "", label: uiT("ui.vbide.settings.editorFontFamily.default") },
  ];

  const configured = settings.editorFontFamily;
  if (
    configured.length > 0 &&
    !installed.some((font) => font.toLowerCase() === configured.toLowerCase())
  ) {
    choices.push({ value: configured, label: configured });
  }

  for (const font of installed) {
    choices.push({ value: font, label: font, group: groupInstalled });
  }

  return choices;
}

/** Builds the localized settings row definitions grouped logically by category. */
function buildOptions(): SettingRowDefinition[] {
  return [
    // Appearance
    {
      key: "language",
      category: "appearance",
      kind: "choice",
      label: uiT("ui.views.sidebar.language"),
      description: uiT("ui.vbide.settings.language.description"),
      // Strictly sorted A to Z by the English spelling of the language name.
      choices: XLIDE_LANGUAGE_OPTIONS.map((option) => ({
        value: option.code,
        label: option.nativeLabel,
      })),
      forceLtr: true,
    },
    {
      key: "uiFontSize",
      category: "appearance",
      kind: "number",
      label: uiT("ui.vbide.settings.uiFontSize.label"),
      description: uiT("ui.vbide.settings.uiFontSize.description"),
      min: MIN_UI_FONT_SIZE,
      max: MAX_UI_FONT_SIZE,
    },
    {
      key: "toolPaneFontSize",
      category: "appearance",
      kind: "number",
      label: uiT("ui.vbide.settings.toolPaneFontSize.label"),
      description: uiT("ui.vbide.settings.toolPaneFontSize.description"),
      min: MIN_TOOL_PANE_FONT_SIZE,
      max: MAX_TOOL_PANE_FONT_SIZE,
    },
    {
      key: "editorFontFamily",
      category: "appearance",
      kind: "choice",
      label: uiT("ui.vbide.settings.editorFontFamily.label"),
      description: uiT("ui.vbide.settings.editorFontFamily.description"),
      choices: buildEditorFontChoices(),
    },
    {
      key: "editorZoom",
      category: "appearance",
      kind: "number",
      label: uiT("ui.vbide.settings.editorZoom.label"),
      description: uiT("ui.vbide.settings.editorZoom.description"),
      min: MIN_EDITOR_ZOOM,
      max: MAX_EDITOR_ZOOM,
    },
    {
      key: "indentGuideStyle",
      category: "appearance",
      kind: "choice",
      label: uiT("ui.vbide.settings.indentGuideStyle.label"),
      description: uiT("ui.vbide.settings.indentGuideStyle.description"),
      choices: [
        { value: "solid", label: uiT("ui.vbide.settings.indentGuideStyle.solid") },
        { value: "dashed", label: uiT("ui.vbide.settings.indentGuideStyle.dashed") },
        { value: "dotted", label: uiT("ui.vbide.settings.indentGuideStyle.dotted") },
        { value: "off", label: uiT("ui.vbide.settings.indentGuideStyle.off") },
      ],
    },
    {
      key: "minimap",
      category: "appearance",
      kind: "toggle",
      label: uiT("ui.vbide.settings.minimap.label"),
      description: uiT("ui.vbide.settings.minimap.description"),
    },
    {
      key: "codeLens",
      category: "appearance",
      kind: "toggle",
      label: uiT("ui.vbide.settings.codeLens.label"),
      description: uiT("ui.vbide.settings.codeLens.description"),
    },
    {
      key: "highlightOccurrences",
      category: "appearance",
      kind: "toggle",
      label: uiT("ui.vbide.settings.highlightOccurrences.label"),
      description: uiT("ui.vbide.settings.highlightOccurrences.description"),
    },

    // Editor (Code Style formatting, auto-styling & Smart Enter style live in the Code Style modal)
    {
      key: "wordNavigation",
      category: "editor",
      kind: "choice",
      label: uiT("ui.vbide.settings.wordNavigation.label"),
      description: uiT("ui.vbide.settings.wordNavigation.description"),
      choices: [
        { value: "wordStart", label: uiT("ui.vbide.settings.wordNavigation.wordStart") },
        { value: "wordEnd", label: uiT("ui.vbide.settings.wordNavigation.wordEnd") },
      ],
    },
    {
      key: "hoverPopup",
      category: "editor",
      kind: "choice",
      label: uiT("ui.vbide.settings.hoverPopup.label"),
      description: uiT("ui.vbide.settings.hoverPopup.description"),
      choices: [
        { value: "always", label: uiT("ui.vbide.settings.hoverPopup.always") },
        { value: "breakOnly", label: uiT("ui.vbide.settings.hoverPopup.breakOnly") },
        { value: "never", label: uiT("ui.vbide.settings.hoverPopup.never") },
      ],
    },
    {
      key: "immediateFreeEditMode",
      category: "editor",
      kind: "toggle",
      label: uiT("ui.vbide.settings.immediateFreeEditMode.label"),
      description: uiT("ui.vbide.settings.immediateFreeEditMode.description"),
    },
    {
      key: "debugInlineValues",
      category: "editor",
      kind: "prefToggle",
      label: uiT("ui.vbide.settings.debugInlineValues.label"),
      description: uiT("ui.vbide.settings.debugInlineValues.description"),
    },
    {
      key: "callStackMode",
      category: "editor",
      kind: "choice",
      label: uiT("ui.vbide.settings.callStackMode.label"),
      description: uiT("ui.vbide.settings.callStackMode.description"),
      choices: [
        { value: "current", label: uiT("ui.vbide.settings.callStackMode.current") },
        { value: "fullChain", label: uiT("ui.vbide.settings.callStackMode.fullChain") },
      ],
    },
    {
      key: "vimMode",
      category: "editor",
      kind: "toggle",
      label: uiT("ui.vbide.settings.vimMode.label"),
      description: uiT("ui.vbide.settings.vimMode.description"),
      detail: uiT("ui.vbide.settings.vimMode.detail"),
    },

    // Explorer & Tabs
    {
      key: "treeFollowsEditor",
      category: "explorer",
      kind: "toggle",
      label: uiT("ui.vbide.settings.treeFollows.label"),
      description: uiT("ui.vbide.settings.treeFollows.description"),
    },
    {
      key: "explorerFolderAutoCollapse",
      category: "explorer",
      kind: "choice",
      label: uiT("ui.vbide.settings.folderAutoCollapse.label"),
      description: uiT("ui.vbide.settings.folderAutoCollapse.description"),
      choices: [
        { value: "keepOpen", label: uiT("ui.vbide.settings.folderAutoCollapse.keepOpen") },
        {
          value: "onEditorFollow",
          label: uiT("ui.vbide.settings.folderAutoCollapse.onEditorFollow"),
        },
        { value: "always", label: uiT("ui.vbide.settings.folderAutoCollapse.always") },
      ],
    },
    {
      key: "explorerModuleAutoCollapse",
      category: "explorer",
      kind: "choice",
      label: uiT("ui.vbide.settings.moduleAutoCollapse.label"),
      description: uiT("ui.vbide.settings.moduleAutoCollapse.description"),
      choices: [
        { value: "always", label: uiT("ui.vbide.settings.moduleAutoCollapse.always") },
        {
          value: "onEditorFollow",
          label: uiT("ui.vbide.settings.moduleAutoCollapse.onEditorFollow"),
        },
        { value: "keepOpen", label: uiT("ui.vbide.settings.moduleAutoCollapse.keepOpen") },
      ],
    },
    {
      key: "explorerPersonalWorkbookMode",
      category: "explorer",
      kind: "choice",
      label: uiT("ui.vbide.settings.personalWorkbookMode.label"),
      description: uiT("ui.vbide.settings.personalWorkbookMode.description"),
      choices: [
        { value: "noChange", label: uiT("ui.vbide.settings.personalWorkbookMode.noChange") },
        { value: "pinToBottom", label: uiT("ui.vbide.settings.personalWorkbookMode.pinToBottom") },
        { value: "hidden", label: uiT("ui.vbide.settings.personalWorkbookMode.hidden") },
      ],
    },
    {
      key: "outlineAutoExpand",
      category: "explorer",
      kind: "toggle",
      label: uiT("ui.vbide.settings.outlineAutoExpand.label"),
      description: uiT("ui.vbide.settings.outlineAutoExpand.description"),
    },

    // Badges
    {
      key: "explorerHideProblemBadges",
      category: "badges",
      kind: "toggle",
      invert: true,
      label: uiT("ui.vbide.settings.explorerShowProblemBadges.label"),
      description: uiT("ui.vbide.settings.explorerShowProblemBadges.description"),
    },
    {
      key: "editorHideTabProblemBadges",
      category: "badges",
      kind: "toggle",
      invert: true,
      label: uiT("ui.vbide.settings.editorShowTabProblemBadges.label"),
      description: uiT("ui.vbide.settings.editorShowTabProblemBadges.description"),
    },

    // Designer
    {
      key: "designerGridSize",
      category: "designer",
      kind: "number",
      label: uiT("ui.vbide.settings.gridSize.label"),
      description: uiT("ui.vbide.settings.gridSize.description"),
      min: 2,
      max: 24,
    },

    // Sync & Updates
    {
      key: "applyAttributesOnSave",
      category: "sync",
      kind: "toggle",
      label: uiT("ui.vbide.settings.applyAttributes.label"),
      description: uiT("ui.vbide.settings.applyAttributes.description"),
    },
    {
      key: "updateCheckOnStart",
      category: "sync",
      kind: "toggle",
      label: uiT("ui.vbide.settings.updateCheck.label"),
      description: uiT("ui.vbide.settings.updateCheck.description"),
    },
  ];
}

/**
 * The panes the Panes menu shows and hides. Supplied by the shell, because pane visibility is
 * page-local arrangement rather than a setting the host persists: it lives with the dock
 * layout, and this is the route back for a pane that was closed with its X.
 */
export interface PaneVisibilityControl {
  list(): { name: string; title: string; open: boolean; permanent: boolean }[];
  setOpen(name: string, open: boolean): void;
  moveTo(name: string, side: "left" | "right" | "top" | "bottom"): boolean;
}

/** Closes the Panes menu that is open, listeners and all; null while none is. */
let closePanesMenu: (() => void) | null = null;

registerPopupDisposer("panes-menu", () => closePanesMenu?.());
registerModalBeforeOpen(() => closePanesMenu?.());

export function openPanesMenu(panes: PaneVisibilityControl, anchor: HTMLElement): void {
  if (closePanesMenu !== null) {
    closePanesMenu();
    return;
  }
  dismissPopups("panes-menu");

  const menu = document.createElement("div");
  menu.id = "panes-menu";
  menu.className = "menu-dropdown";
  menu.dataset.sf = sf("xl-menu-dropdown");
  menu.setAttribute("role", "menu");
  menu.setAttribute("aria-label", uiT("ui.vbide.toolbar.cmd.openPanes"));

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
    if (isImeComposing(event)) {
      return;
    }
    if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      dismiss();
      anchor.focus();
      return;
    }

    if (
      event.key === "ArrowDown" ||
      event.key === "ArrowUp" ||
      event.key === "Home" ||
      event.key === "End"
    ) {
      const enabled = [...menu.querySelectorAll<HTMLButtonElement>("button:not([disabled])")];
      if (enabled.length === 0) return;
      event.preventDefault();
      event.stopPropagation();
      const idx = enabled.indexOf(document.activeElement as HTMLButtonElement);
      let next: number;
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
    const held = menu.contains(document.activeElement)
      ? ((document.activeElement as HTMLElement).dataset.pane ?? null)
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
      label.textContent = pane.permanent
        ? uiT("ui.vbide.pane.alwaysShown", { title: pane.title })
        : pane.title;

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

  const box = anchor.getBoundingClientRect();
  const pos = positionAnchoredPopup(
    box,
    { width: menu.offsetWidth, height: menu.offsetHeight },
    { width: window.innerWidth, height: window.innerHeight },
    { align: "start", rtl: document.documentElement.dir === "rtl", gap: 4, margin: 4 },
  );
  menu.style.left = `${pos.left}px`;
  menu.style.top = `${pos.top}px`;
  if (pos.maxHeight !== undefined) {
    menu.style.maxHeight = `${pos.maxHeight}px`;
  }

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
 * host echoes, and re-renders its copy in place when the UI language changes.
 */
export function openSettingsDialog(
  update: <K extends keyof EditorSettings>(key: K, value: EditorSettings[K]) => void,
  closed: () => void,
  onResetAll?: () => void,
  onOpenNativeOptions?: () => void,
  onOpenCodeStyle?: () => void,
): void {
  if (focusExistingModal("settings-backdrop", "#settings-card select, #settings-card input")) {
    return;
  }

  let stopSettings = (): void => {};
  let stopLanguage = (): void => {};
  const closeInfoTooltips: Array<() => boolean> = [];

  const { card, dismiss } = openModal({
    backdropId: "settings-backdrop",
    cardId: "settings-card",
    label: uiT("ui.vbide.settings.title"),
    shouldDismissOnEscape: (event) => {
      let dismissed = false;
      for (const closeOne of closeInfoTooltips) {
        if (closeOne()) {
          dismissed = true;
        }
      }
      if (dismissed) {
        event.preventDefault();
        event.stopPropagation();
        return false;
      }
      return true;
    },
    closed: () => {
      closeInfoTooltips.length = 0;
      stopSettings();
      stopLanguage();
      closed();
    },
  });
  card.dataset.sf = sf("xl-settings-card");

  const head = document.createElement("div");
  head.id = "settings-head";
  head.className = "modal-head";

  const title = document.createElement("span");

  const headActions = document.createElement("div");
  headActions.className = "settings-head-actions";

  let nativeOptionsBtn: HTMLButtonElement | null = null;
  if (onOpenNativeOptions) {
    nativeOptionsBtn = document.createElement("button");
    nativeOptionsBtn.type = "button";
    nativeOptionsBtn.id = "settings-native-options";
    nativeOptionsBtn.className = "settings-head-btn";
    nativeOptionsBtn.addEventListener("click", () => {
      dismiss();
      onOpenNativeOptions();
    });
    headActions.appendChild(nativeOptionsBtn);
  }

  let resetAllBtn: HTMLButtonElement | null = null;
  if (onResetAll) {
    resetAllBtn = document.createElement("button");
    resetAllBtn.type = "button";
    resetAllBtn.id = "settings-reset-all";
    resetAllBtn.className = "settings-head-btn settings-reset-all-btn";
    resetAllBtn.addEventListener("click", () => {
      openConfirmModal({
        backdropId: "reset-all-settings-backdrop",
        cardId: "reset-all-settings-card",
        label: uiT("ui.vbide.settings.resetAll.confirmTitle"),
        title: uiT("ui.vbide.settings.resetAll.confirmTitle"),
        detail: uiT("ui.vbide.settings.resetAll.confirmDetail"),
        defaultValue: false,
        actions: [
          { label: uiT("ui.vbide.confirm.cancel"), value: false, autoFocus: true },
          { label: uiT("ui.vbide.settings.resetAll.button"), value: true, variant: "danger" },
        ],
        onClosed: (confirmed) => {
          if (confirmed) {
            onResetAll();
          }
          resetAllBtn?.focus();
        },
      });
    });
    headActions.appendChild(resetAllBtn);
  }

  const close = createModalCloseButton({
    id: "settings-close",
    onClose: dismiss,
  });

  headActions.appendChild(close);
  head.append(title, headActions);
  card.appendChild(head);

  const controls = document.createElement("div");
  controls.className = "settings-controls";
  controls.dataset.sf = sfSlot("xl-settings-card", "@controls");

  const filterRow = document.createElement("div");
  filterRow.className = "settings-filter-row";
  const filterInput = document.createElement("input");
  filterInput.id = "settings-filter";
  filterInput.type = "search";
  filterInput.className = "settings-filter-input";
  filterInput.dataset.escapeClear = "true";
  filterRow.appendChild(filterInput);

  let activeCategory: SettingsCategory | "all" = "all";
  const tabsRow = document.createElement("div");
  tabsRow.className = "settings-tabs";
  tabsRow.setAttribute("role", "tablist");
  const tabButtons: { id: SettingsCategory | "all"; labelKey: string; btn: HTMLButtonElement }[] =
    [];
  for (const cat of SETTINGS_CATEGORIES) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "settings-tab" + (cat.id === activeCategory ? " active" : "");
    btn.dataset.settingsCategory = cat.id;
    btn.setAttribute("role", "tab");
    btn.setAttribute("aria-selected", String(cat.id === activeCategory));
    btn.textContent = uiT(cat.labelKey);
    btn.addEventListener("click", () => {
      activeCategory = cat.id;
      for (const entry of tabButtons) {
        const isCurrent = entry.id === activeCategory;
        entry.btn.classList.toggle("active", isCurrent);
        entry.btn.setAttribute("aria-selected", String(isCurrent));
      }
      applyFilter();
      rowsHost.scrollTop = 0;
    });
    tabButtons.push({ id: cat.id, labelKey: cat.labelKey, btn });
    tabsRow.appendChild(btn);
  }

  controls.append(filterRow, tabsRow);
  card.appendChild(controls);

  const rowsHost = document.createElement("div");
  rowsHost.id = "settings-rows";
  rowsHost.dataset.sf = sfSlot("xl-settings-card", "@rows");
  card.appendChild(rowsHost);

  const emptyFilter = document.createElement("div");
  emptyFilter.className = "settings-list-empty";
  emptyFilter.hidden = true;
  card.appendChild(emptyFilter);

  const refreshers: (() => void)[] = [];
  const copyUpdaters: ((optionsByKey: ReadonlyMap<string, SettingRowDefinition>) => void)[] = [];
  const optionRows: { row: HTMLElement; category: SettingsCategory; text: string }[] = [];
  const sectionHeaders = new Map<SettingsCategory, { el: HTMLElement; labelKey: string }>();

  const applyFilter = (): void => {
    const needle = filterInput.value.trim().toLowerCase();
    const visibleByCategory = new Map<SettingsCategory, number>();
    let visibleCount = 0;
    for (const entry of optionRows) {
      const catMatch = activeCategory === "all" || entry.category === activeCategory;
      const textMatch = needle.length === 0 || entry.text.includes(needle);
      const hide = !catMatch || !textMatch;
      entry.row.hidden = hide;
      if (!hide) {
        visibleCount++;
        visibleByCategory.set(entry.category, (visibleByCategory.get(entry.category) ?? 0) + 1);
      }
    }
    for (const [cat, header] of sectionHeaders) {
      const count = visibleByCategory.get(cat) ?? 0;
      header.el.hidden = count === 0 || activeCategory !== "all";
    }
    emptyFilter.hidden = visibleCount > 0;
    if (visibleCount === 0) {
      emptyFilter.textContent = uiT("ui.vbide.settings.noMatches", {
        query: filterInput.value.trim(),
      });
    }
  };

  const refresh = (): void => {
    for (const apply of refreshers) {
      apply();
    }
  };

  const syncHeaderCopy = (): void => {
    card.setAttribute("aria-label", uiT("ui.vbide.settings.title"));
    title.textContent = uiT("ui.vbide.settings.title");
    if (nativeOptionsBtn) {
      nativeOptionsBtn.textContent = uiT("ui.vbide.toolbar.cmd.nativeVbeOptions");
      nativeOptionsBtn.title = uiT("ui.vbide.settings.nativeVbeOptions.tooltip");
    }
    if (resetAllBtn) {
      resetAllBtn.textContent = uiT("ui.vbide.settings.resetAll.button");
      resetAllBtn.title = uiT("ui.vbide.settings.resetAll.button");
    }
    close.title = uiT("ui.vbide.settings.closeEsc");
    close.setAttribute("aria-label", uiT("ui.vbide.settings.closeAria"));
    filterInput.placeholder = uiT("ui.webviews.globalSettings.searchPlaceholder");
    filterInput.setAttribute("aria-label", uiT("ui.vbide.settings.filterAria"));
    for (const tab of tabButtons) {
      tab.btn.textContent = uiT(tab.labelKey);
    }
    for (const header of sectionHeaders.values()) {
      header.el.textContent = uiT(header.labelKey);
    }
  };

  const populateSelectChoices = (
    select: HTMLSelectElement,
    option: Extract<SettingRowDefinition, { kind: "choice" }>,
  ): void => {
    const groups = new Map<string, HTMLOptGroupElement>();
    select.replaceChildren();
    for (const choice of option.choices) {
      const entry = document.createElement("option");
      entry.value = choice.value;
      entry.textContent = choice.label;
      if (option.key === "language") {
        entry.lang = choice.value;
      }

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
  };

  syncHeaderCopy();

  const ensureSectionHeader = (category: SettingsCategory): void => {
    if (sectionHeaders.has(category)) {
      return;
    }
    const def = SETTINGS_CATEGORIES.find((entry) => entry.id === category);
    const labelKey = def?.labelKey ?? "ui.vbide.settings.cat.all";
    const heading = document.createElement("div");
    heading.dataset.sf = sf("xl-section-head", "band");
    heading.className = "settings-section-head";
    heading.dataset.settingsSection = category;
    heading.textContent = uiT(labelKey);
    sectionHeaders.set(category, { el: heading, labelKey });
    rowsHost.appendChild(heading);
  };

  const optionSearchText = (option: ReturnType<typeof buildOptions>[number]): string => {
    const parts = [option.key, option.category, option.label, option.description];
    if ("detail" in option && typeof option.detail === "string") {
      parts.push(option.detail);
    }
    if (option.kind === "choice") {
      for (const choice of option.choices) {
        parts.push(choice.value, choice.label);
      }
    }
    if (option.key === "callStackMode") {
      parts.push("debug", "debug.callStackMode");
    } else if (option.key === "explorerPersonalWorkbookMode") {
      parts.push("xlstart", "personal", "personal.xlsb", "personal.xlsm", "normal.dotm", "startup");
    } else if (option.key === "explorerFolderAutoCollapse") {
      parts.push("explorer.folderAutoCollapse", "folders");
    } else if (option.key === "explorerModuleAutoCollapse") {
      parts.push("explorer.moduleAutoCollapse", "modules", "procedures", "accordion");
    } else if (option.key === "highlightOccurrences") {
      parts.push(
        "editor.highlightOccurrences",
        "occurrencesHighlight",
        "selectionHighlight",
        "word",
        "click",
        "highlight",
      );
    } else if (option.key === "wordNavigation") {
      parts.push(
        "editor.wordNavigation",
        "ctrl+right",
        "ctrl+left",
        "cursor",
        "arrow",
        "vbe",
        "vscode",
        "wordstart",
        "wordend",
      );
    } else if (option.key === "hoverPopup") {
      parts.push(
        "editor.hoverPopup",
        "hover",
        "quick info",
        "quickinfo",
        "tooltip",
        "datatip",
        "popup",
        "ctrl+i",
        "mouse",
        "break",
        "vbe",
        "always",
        "breakonly",
        "never",
      );
    }
    return parts.join(" ").toLowerCase();
  };

  let insertedCodeStyleLauncher = false;
  for (const option of buildOptions()) {
    ensureSectionHeader(option.category);
    if (option.category === "editor" && !insertedCodeStyleLauncher && onOpenCodeStyle) {
      insertedCodeStyleLauncher = true;
      const csRow = document.createElement("div");
      csRow.className = "settings-row";
      csRow.id = "setting-codeStyle-row";

      const csText = document.createElement("div");
      csText.className = "settings-text";

      const csLabel = document.createElement("div");
      csLabel.className = "settings-label";

      const csDesc = document.createElement("div");
      csDesc.className = "settings-description";

      csText.append(csLabel, csDesc);

      const csBtn = document.createElement("button");
      csBtn.type = "button";
      csBtn.id = "setting-open-codeStyle";
      csBtn.dataset.sf = sf("xl-btn", "compact", "primary");
      csBtn.addEventListener("click", () => {
        dismiss();
        onOpenCodeStyle();
      });

      csRow.append(csText, csBtn);

      const refreshCodeStyleRow = (): void => {
        const cs = currentSettings().codeStyle;
        const enabled = Object.keys(resolveCodeStyleSettings(cs).rules).length;
        const presetName = codeStylePresetDisplayName(cs);
        csLabel.textContent = uiT("ui.vbide.settings.codeStyle.label");
        csDesc.textContent = cs.enabled
          ? uiT("ui.vbide.settings.codeStyle.description", {
              preset: presetName,
              enabled,
              total: RULES.length,
            })
          : uiT("ui.vbide.settings.codeStyle.descriptionOff", {
              preset: presetName,
            });
        csBtn.textContent = uiT("ui.vbide.settings.codeStyle.open");
      };
      refreshCodeStyleRow();
      refreshers.push(refreshCodeStyleRow);

      const csEntry = {
        row: csRow,
        category: "editor" as SettingsCategory,
        text: [
          "code style format indent size preset auto style align as option explicit",
          "smart enter block layout comment spacing option explicit declare variable",
          "wrapping blank lines casing keywords identifiers line endings",
          csLabel.textContent ?? "",
          csDesc.textContent ?? "",
          csBtn.textContent ?? "",
        ]
          .join(" ")
          .toLowerCase(),
      };
      optionRows.push(csEntry);
      copyUpdaters.push(() => {
        refreshCodeStyleRow();
        const extra =
          `${csLabel.textContent ?? ""} ${csDesc.textContent ?? ""} ${csBtn.textContent ?? ""}`.toLowerCase();
        if (!csEntry.text.includes(extra)) {
          csEntry.text = `${csEntry.text} ${extra}`;
        }
      });

      rowsHost.appendChild(csRow);
    }
    const row = document.createElement("div");
    row.className = "settings-row";
    const rowEntry = {
      row,
      category: option.category,
      text: optionSearchText(option),
    };
    optionRows.push(rowEntry);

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

    let detailId: string | null = null;
    let moreBtn: HTMLButtonElement | null = null;
    let detailEl: HTMLDivElement | null = null;
    if ("detail" in option && typeof option.detail === "string") {
      detailId = `setting-${option.key}-detail`;

      const more = document.createElement("button");
      more.type = "button";
      more.id = `setting-${option.key}-more`;
      more.className = "settings-more";
      more.dataset.sf = sf("xl-info-btn");
      moreBtn = more;

      const glyph = document.createElement("span");
      glyph.setAttribute("aria-hidden", "true");
      glyph.textContent = "i";
      more.appendChild(glyph);

      more.setAttribute(
        "aria-label",
        uiT("ui.vbide.settings.aboutOption", { label: option.label }),
      );
      more.setAttribute("aria-expanded", "false");
      more.setAttribute("aria-controls", detailId);
      more.dataset.escapeFirst = "true";

      const detail = document.createElement("div");
      detail.className = "settings-detail";
      detail.id = detailId;
      detail.dataset.sf = sf("xl-info-tooltip");
      detail.setAttribute("role", "tooltip");
      detail.hidden = true;
      detail.textContent = option.detail;
      detailEl = detail;

      let hideTimer = 0;
      const cancelHide = (): void => {
        if (hideTimer !== 0) {
          window.clearTimeout(hideTimer);
          hideTimer = 0;
        }
      };

      const show = (open: boolean): void => {
        cancelHide();
        more.setAttribute("aria-expanded", String(open));
        detail.classList.remove("above");
        detail.style.removeProperty("transform");
        detail.hidden = !open;

        if (!open) {
          return;
        }

        const cardRect = card.getBoundingClientRect();
        const limitBottom = Math.min(window.innerHeight, cardRect.bottom) - 8;
        const limitTop = Math.max(8, cardRect.top + 8);
        let detailRect = detail.getBoundingClientRect();
        if (detailRect.bottom > limitBottom) {
          detail.classList.add("above");
          detailRect = detail.getBoundingClientRect();
          if (detailRect.top < limitTop) {
            detail.classList.remove("above");
            detailRect = detail.getBoundingClientRect();
          }
        }

        // Clamp horizontally within the card and viewport so narrow windows never clip the tooltip.
        const minLeft = Math.max(8, cardRect.left + 8);
        const maxRight = Math.min(window.innerWidth - 8, cardRect.right - 8);
        let shiftX = 0;
        if (detailRect.right > maxRight) {
          shiftX = maxRight - detailRect.right;
        }
        if (detailRect.left + shiftX < minLeft) {
          shiftX = minLeft - detailRect.left;
        }
        if (shiftX !== 0) {
          detail.style.transform = `translateX(${Math.round(shiftX)}px)`;
        }
      };

      more.addEventListener("pointerenter", () => show(true));
      detail.addEventListener("pointerenter", cancelHide);
      more.addEventListener("focus", () => show(true));
      more.addEventListener("blur", () => show(false));
      more.addEventListener("click", () => show(more.getAttribute("aria-expanded") !== "true"));

      const leave = (event: PointerEvent): void => {
        const to = event.relatedTarget;
        if (!(to instanceof Node) || (!more.contains(to) && !detail.contains(to))) {
          if (document.activeElement !== more) {
            cancelHide();
            // Short grace window so crossing the vertical gap into the tooltip does not dismiss it.
            hideTimer = window.setTimeout(() => {
              hideTimer = 0;
              if (
                document.activeElement !== more &&
                !more.matches(":hover") &&
                !detail.matches(":hover")
              ) {
                show(false);
              }
            }, 120);
          }
        }
      };

      more.addEventListener("pointerleave", leave);
      detail.addEventListener("pointerleave", leave);

      more.addEventListener("keydown", (event) => {
        if (event.key === "Escape" && more.getAttribute("aria-expanded") === "true") {
          event.preventDefault();
          event.stopPropagation();
          show(false);
        }
      });

      closeInfoTooltips.push(() => {
        if (more.getAttribute("aria-expanded") !== "true") {
          return false;
        }
        show(false);
        return true;
      });

      const beside = document.createElement("span");
      beside.className = "settings-label-row";
      label.replaceWith(beside);
      beside.append(label, more, detail);
    }

    let control: HTMLElement;
    let choiceSelect: HTMLSelectElement | null = null;
    if (option.kind === "choice") {
      const select = document.createElement("select");
      select.id = `setting-${option.key}`;
      select.dataset.sf = sf("xl-select");
      if (option.forceLtr) {
        select.dir = "ltr";
      }
      populateSelectChoices(select, option);
      choiceSelect = select;

      select.addEventListener("change", () => {
        update(option.key, select.value as never);
      });

      let lastInstalledFontsKey =
        option.key === "editorFontFamily"
          ? currentSettings().installedMonospaceFonts.join("\0")
          : "";
      refreshers.push(() => {
        if (option.key === "language") {
          select.value = currentSettings().language || getActiveUiLanguage();
        } else if (option.key === "editorFontFamily") {
          const latest = currentSettings();
          const desired = latest.editorFontFamily;
          const installedKey = latest.installedMonospaceFonts.join("\0");
          const resolveOptionValue = (): string | null => {
            if (desired.length === 0) {
              return "";
            }
            const exact = Array.from(select.options).find((entry) => entry.value === desired);
            if (exact) {
              return exact.value;
            }
            const folded = desired.toLowerCase();
            const matched = Array.from(select.options).find(
              (entry) => entry.value.toLowerCase() === folded,
            );
            return matched ? matched.value : null;
          };
          let matchedValue = resolveOptionValue();
          if (installedKey !== lastInstalledFontsKey || matchedValue === null) {
            lastInstalledFontsKey = installedKey;
            populateSelectChoices(select, { ...option, choices: buildEditorFontChoices() });
            matchedValue = resolveOptionValue();
          }
          select.value = matchedValue ?? desired;
        } else {
          select.value = String(currentSettings()[option.key]);
        }
      });
      control = select;
    } else if (option.kind === "number") {
      const field = document.createElement("input");
      field.type = "number";
      field.id = `setting-${option.key}`;
      field.min = String(option.min);
      field.max = String(option.max);
      field.step = "1";

      const readNumber = (): number => {
        const current = currentSettings();
        return option.key === "toolPaneFontSize"
          ? effectiveToolPaneFontSize(current)
          : current[option.key];
      };

      field.addEventListener("change", () => {
        if (field.value.trim() === "") {
          field.value = String(readNumber());
          return;
        }

        const asked = Math.round(Number(field.value));
        const legal = Math.min(
          option.max,
          Math.max(option.min, Number.isFinite(asked) ? asked : option.min),
        );
        field.value = String(legal);
        update(option.key, legal as never);
      });

      refreshers.push(() => {
        field.value = String(readNumber());
      });
      control = field;
    } else if (option.kind === "prefToggle") {
      const toggle = document.createElement("input");
      toggle.type = "checkbox";
      toggle.id = `setting-${option.key}`;

      toggle.addEventListener("change", () => {
        writeUiPreference(option.key, toggle.checked ? "true" : "false", { notify: true });
      });

      refreshers.push(() => {
        toggle.checked = readUiPreference(option.key) !== "false";
      });
      control = toggle;
    } else {
      const toggle = document.createElement("input");
      toggle.type = "checkbox";
      toggle.id = `setting-${option.key}`;
      const invert = option.invert === true;

      toggle.addEventListener("change", () => {
        update(option.key, (invert ? !toggle.checked : toggle.checked) as never);
      });

      refreshers.push(() => {
        const value = currentSettings()[option.key];
        toggle.checked = invert ? !value : value;
      });
      control = toggle;
    }

    if (detailId !== null) {
      control.setAttribute("aria-describedby", detailId);
    }

    copyUpdaters.push((optionsByKey) => {
      const latest = optionsByKey.get(option.key);
      if (!latest) {
        return;
      }
      label.textContent = latest.label;
      description.textContent = latest.description;
      if (moreBtn) {
        moreBtn.setAttribute(
          "aria-label",
          uiT("ui.vbide.settings.aboutOption", { label: latest.label }),
        );
      }
      if (detailEl && "detail" in latest && typeof latest.detail === "string") {
        detailEl.textContent = latest.detail;
      }
      // Keep `<select id="setting-language">` option nodes untouched during keyboard navigation.
      if (choiceSelect && latest.kind === "choice" && latest.key !== "language") {
        const heldValue = choiceSelect.value;
        populateSelectChoices(choiceSelect, latest);
        choiceSelect.value = heldValue;
      }
      const nextSearchable = optionSearchText(latest);
      if (!rowEntry.text.includes(nextSearchable)) {
        rowEntry.text = `${rowEntry.text} ${nextSearchable}`;
      }
    });

    row.append(text, control);
    rowsHost.appendChild(row);

    if (option.key === "editorHideTabProblemBadges") {
      // Per-pane badge visibility toggles directly inside the Badges section.
      const paneRow = document.createElement("div");
      paneRow.className = "settings-row settings-row-stack";
      paneRow.id = "setting-pane-badges-row";

      const paneHead = document.createElement("div");
      paneHead.className = "settings-badges-head";

      const paneText = document.createElement("div");
      paneText.className = "settings-text";

      const paneLabel = document.createElement("div");
      paneLabel.className = "settings-label";
      paneLabel.textContent = uiT("ui.vbide.settings.paneBadges.label");

      const paneDesc = document.createElement("div");
      paneDesc.className = "settings-description";
      paneDesc.textContent = uiT("ui.vbide.settings.paneBadges.description");

      paneText.append(paneLabel, paneDesc);

      const paneActions = document.createElement("div");
      paneActions.className = "settings-badges-actions";

      const showAllBtn = document.createElement("button");
      showAllBtn.type = "button";
      showAllBtn.id = "setting-pane-badges-show-all";
      showAllBtn.className = "settings-list-add";
      showAllBtn.textContent = uiT("ui.vbide.settings.paneBadges.showAll");
      showAllBtn.addEventListener("click", () => {
        update("hiddenPaneBadges", []);
      });

      const hideAllBtn = document.createElement("button");
      hideAllBtn.type = "button";
      hideAllBtn.id = "setting-pane-badges-hide-all";
      hideAllBtn.className = "settings-list-add";
      hideAllBtn.textContent = uiT("ui.vbide.settings.paneBadges.hideAll");
      hideAllBtn.addEventListener("click", () => {
        update("hiddenPaneBadges", [...BADGE_CAPABLE_PANES]);
      });

      paneActions.append(showAllBtn, hideAllBtn);
      paneHead.append(paneText, paneActions);

      const paneGrid = document.createElement("div");
      paneGrid.className = "settings-pane-badges-grid";

      const paneCheckboxes: {
        pane: (typeof BADGE_CAPABLE_PANES)[number];
        input: HTMLInputElement;
        caption: HTMLSpanElement;
      }[] = [];

      for (const pane of BADGE_CAPABLE_PANES) {
        const item = document.createElement("label");
        item.className = "settings-pane-badge-item";

        const input = document.createElement("input");
        input.type = "checkbox";
        input.id = `setting-paneBadge-${pane}`;
        input.dataset.paneBadge = pane;
        input.addEventListener("change", () => {
          const current = currentSettings().hiddenPaneBadges;
          const next = input.checked
            ? current.filter((entry) => entry !== pane)
            : current.includes(pane)
              ? current
              : [...current, pane];
          update("hiddenPaneBadges", next);
        });

        const caption = document.createElement("span");
        caption.className = "settings-pane-badge-name";
        caption.textContent = uiT(PANE_TITLE_KEY[pane]);

        const preview = document.createElement("span");
        preview.className = "tab-badge";
        preview.dataset.badgeType = DEFAULT_PANE_BADGE_TYPE[pane];
        preview.setAttribute("aria-hidden", "true");
        preview.textContent = "3";

        item.append(input, caption, preview);
        paneGrid.appendChild(item);
        paneCheckboxes.push({ pane, input, caption });
      }

      const refreshPaneBadges = (): void => {
        const hidden = new Set(currentSettings().hiddenPaneBadges);
        let hiddenCount = 0;
        for (const entry of paneCheckboxes) {
          const isHidden = hidden.has(entry.pane);
          entry.input.checked = !isHidden;
          if (isHidden) {
            hiddenCount++;
          }
        }
        showAllBtn.disabled = hiddenCount === 0;
        hideAllBtn.disabled = hiddenCount === BADGE_CAPABLE_PANES.length;
      };

      refreshers.push(refreshPaneBadges);
      paneRow.append(paneHead, paneGrid);

      const paneEntry = {
        row: paneRow,
        category: "badges" as SettingsCategory,
        text: `badges pane tabs ${BADGE_CAPABLE_PANES.join(" ")} ${paneLabel.textContent} ${paneDesc.textContent} ${paneCheckboxes.map((e) => e.caption.textContent).join(" ")}`.toLowerCase(),
      };
      optionRows.push(paneEntry);

      copyUpdaters.push(() => {
        paneLabel.textContent = uiT("ui.vbide.settings.paneBadges.label");
        paneDesc.textContent = uiT("ui.vbide.settings.paneBadges.description");
        showAllBtn.textContent = uiT("ui.vbide.settings.paneBadges.showAll");
        hideAllBtn.textContent = uiT("ui.vbide.settings.paneBadges.hideAll");
        for (const entry of paneCheckboxes) {
          entry.caption.textContent = uiT(PANE_TITLE_KEY[entry.pane]);
        }
        const nextSearchable =
          `${paneLabel.textContent} ${paneDesc.textContent} ${paneCheckboxes.map((e) => e.caption.textContent).join(" ")}`.toLowerCase();
        if (!paneEntry.text.includes(nextSearchable)) {
          paneEntry.text = `${paneEntry.text} ${nextSearchable}`;
        }
      });

      rowsHost.appendChild(paneRow);
    }
  }

  // Ignored projects (#344): a list of project paths or file names excluded from Problems,
  // linting, and the Tests pane.
  {
    ensureSectionHeader("sync");
    const row = document.createElement("div");
    row.className = "settings-row settings-row-stack";

    const text = document.createElement("div");
    text.className = "settings-text";

    const label = document.createElement("label");
    label.className = "settings-label";
    label.textContent = uiT("ui.vbide.settings.ignored.label");
    label.htmlFor = "setting-ignoredProjects-input";

    const description = document.createElement("div");
    description.className = "settings-description";
    description.textContent = uiT("ui.vbide.settings.ignored.description");

    text.append(label, description);

    const addRow = document.createElement("div");
    addRow.className = "settings-list-add-row";

    const input = document.createElement("input");
    input.type = "text";
    input.id = "setting-ignoredProjects-input";
    input.className = "settings-list-input";
    input.placeholder = uiT("ui.vbide.settings.ignored.placeholder");

    const addButton = document.createElement("button");
    addButton.type = "button";
    addButton.className = "settings-list-add";
    addButton.textContent = uiT("ui.vbide.settings.ignored.add");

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
      if (isImeComposing(event)) {
        return;
      }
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
        empty.textContent = uiT("ui.vbide.settings.ignored.empty");
        list.appendChild(empty);
        return;
      }

      for (const entry of entries) {
        const item = document.createElement("div");
        item.className = "settings-list-item";

        const caption = document.createElement("span");
        caption.dataset.sf = sf("xl-truncate");
        caption.className = "settings-list-value";
        caption.textContent = entry;

        const remove = document.createElement("button");
        remove.type = "button";
        remove.className = "settings-list-remove";
        remove.textContent = uiT("ui.vbide.settings.ignored.remove");
        remove.setAttribute(
          "aria-label",
          uiT("ui.vbide.settings.ignored.stopIgnoringAria", { entry }),
        );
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
    const ignoredEntry = {
      row,
      category: "sync" as SettingsCategory,
      text: `sync ignored projects exclude linting problems tests ${label.textContent} ${description.textContent}`.toLowerCase(),
    };
    optionRows.push(ignoredEntry);
    copyUpdaters.push(() => {
      label.textContent = uiT("ui.vbide.settings.ignored.label");
      description.textContent = uiT("ui.vbide.settings.ignored.description");
      input.placeholder = uiT("ui.vbide.settings.ignored.placeholder");
      addButton.textContent = uiT("ui.vbide.settings.ignored.add");
      renderIgnored();
      const nextSearchable = `${label.textContent} ${description.textContent}`.toLowerCase();
      if (!ignoredEntry.text.includes(nextSearchable)) {
        ignoredEntry.text = `${ignoredEntry.text} ${nextSearchable}`;
      }
    });
    rowsHost.appendChild(row);
  }

  const refreshLanguageCopyInPlace = (): void => {
    syncHeaderCopy();
    const optionsByKey = new Map<string, SettingRowDefinition>(
      buildOptions().map((opt) => [opt.key, opt]),
    );
    for (const applyCopy of copyUpdaters) {
      applyCopy(optionsByKey);
    }
    refresh();
    applyFilter();
  };

  refresh();
  applyFilter();

  filterInput.addEventListener("input", applyFilter);
  filterInput.addEventListener("keydown", (event) => {
    if (isImeComposing(event)) {
      return;
    }
    if (event.key === "Escape" && filterInput.value.length > 0) {
      event.preventDefault();
      event.stopPropagation();
      filterInput.value = "";
      applyFilter();
    }
  });

  stopSettings = onSettingsApplied(refresh);
  stopLanguage = onDidChangeUiLanguage(refreshLanguageCopyInPlace);

  (card.querySelector("select, input") as HTMLElement | null)?.focus();
}
