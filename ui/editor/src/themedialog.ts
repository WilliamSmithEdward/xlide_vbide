/*
 * Dedicated Color Themes & Theme Editor modal (#473).
 *
 * Hosts all theme selection (custom themes, system/light/dark, built-in color palettes,
 * high-contrast themes) plus full granular customization of syntax tokens (color + bold/italic),
 * editor surface colors, active/debug states, and indent guides with live preview and
 * save/overwrite/rename/delete management.
 */

import {
  CUSTOM_THEME_PREFIX,
  customThemeSlugOf,
  draftToCustomThemeDefinition,
  hexToRgba,
  isLightBackground,
  normalizeHexColor,
  readableBadgeForeground,
  resolveThemeDraft,
  slugifyThemeName,
  type CustomColorKey,
  type CustomTokenKey,
  type ResolvedThemeDraft,
} from "./customthemes.js";
import "./i18nCatalog.js";
import { compareLocaleStrings, isImeComposing, uiT } from "./i18n.js";
import { createModalCloseButton, focusExistingModal, openModal } from "./modal.js";
import { CONTRAST_SYSTEM, PALETTES } from "./palettes.js";
import { positionAnchoredPopup } from "./popupPosition.js";
import { currentSettings, onSettingsApplied, type EditorSettings } from "./settings.js";
import { applyPreviewTheme, preferredTheme, THEME_LIGHT } from "./theme.js";
import { sf, sfSlot } from "./sf.js";

export interface ThemeDialogCallbacks {
  saveSettings: (patch: Partial<EditorSettings>) => void;
  restoreTheme: () => void;
  closed?: () => void;
}

type EditorTab = "syntax" | "editor" | "badges" | "gitTags";

interface TokenRowSpec {
  key: CustomTokenKey;
  labelKey: string;
}

interface ColorRowSpec {
  key: CustomColorKey;
  labelKey: string;
  group: "surface" | "debug" | "guides" | "badges" | "status" | "git" | "tags";
  sample?: string;
}

const TOKEN_ROWS: readonly TokenRowSpec[] = [
  { key: "keyword", labelKey: "ui.vbide.themes.token.keyword" },
  { key: "function", labelKey: "ui.vbide.themes.token.function" },
  { key: "identifier", labelKey: "ui.vbide.themes.token.identifier" },
  { key: "type", labelKey: "ui.vbide.themes.token.type" },
  { key: "hostName", labelKey: "ui.vbide.themes.token.hostName" },
  { key: "constant", labelKey: "ui.vbide.themes.token.constant" },
  { key: "string", labelKey: "ui.vbide.themes.token.string" },
  { key: "number", labelKey: "ui.vbide.themes.token.number" },
  { key: "comment", labelKey: "ui.vbide.themes.token.comment" },
  { key: "operator", labelKey: "ui.vbide.themes.token.operator" },
];

const COLOR_ROWS: readonly ColorRowSpec[] = [
  { key: "background", labelKey: "ui.vbide.themes.color.background", group: "surface" },
  { key: "foreground", labelKey: "ui.vbide.themes.color.foreground", group: "surface" },
  { key: "lineNumber", labelKey: "ui.vbide.themes.color.lineNumber", group: "surface" },
  { key: "codeLens", labelKey: "ui.vbide.themes.color.codeLens", group: "surface" },
  { key: "cursor", labelKey: "ui.vbide.themes.color.cursor", group: "surface" },
  { key: "selection", labelKey: "ui.vbide.themes.color.selection", group: "debug" },
  { key: "lineHighlight", labelKey: "ui.vbide.themes.color.lineHighlight", group: "debug" },
  { key: "executionLine", labelKey: "ui.vbide.themes.color.executionLine", group: "debug" },
  { key: "breakpoint", labelKey: "ui.vbide.themes.color.breakpoint", group: "debug" },
  { key: "indentGuide", labelKey: "ui.vbide.themes.color.indentGuide", group: "guides" },
  {
    key: "indentGuideActive",
    labelKey: "ui.vbide.themes.color.indentGuideActive",
    group: "guides",
  },
  { key: "badgeError", labelKey: "ui.vbide.themes.color.badgeError", group: "badges" },
  { key: "badgeWarn", labelKey: "ui.vbide.themes.color.badgeWarn", group: "badges" },
  { key: "badgeInfo", labelKey: "ui.vbide.themes.color.badgeInfo", group: "badges" },
  { key: "badgeDebug", labelKey: "ui.vbide.themes.color.badgeDebug", group: "badges" },
  { key: "badgeSuccess", labelKey: "ui.vbide.themes.color.badgeSuccess", group: "badges" },
  { key: "error", labelKey: "ui.vbide.themes.color.error", group: "status" },
  { key: "warning", labelKey: "ui.vbide.themes.color.warning", group: "status" },
  { key: "info", labelKey: "ui.vbide.themes.color.info", group: "status" },
  { key: "success", labelKey: "ui.vbide.themes.color.success", group: "status" },
  { key: "gitAdded", labelKey: "ui.vbide.themes.color.gitAdded", group: "git", sample: "A" },
  { key: "gitModified", labelKey: "ui.vbide.themes.color.gitModified", group: "git", sample: "M" },
  { key: "gitDeleted", labelKey: "ui.vbide.themes.color.gitDeleted", group: "git", sample: "D" },
  { key: "gitConflict", labelKey: "ui.vbide.themes.color.gitConflict", group: "git", sample: "!" },
  { key: "tagTodo", labelKey: "ui.vbide.themes.color.tagTodo", group: "tags", sample: "TODO" },
  { key: "tagBug", labelKey: "ui.vbide.themes.color.tagBug", group: "tags", sample: "BUG" },
  { key: "tagFixme", labelKey: "ui.vbide.themes.color.tagFixme", group: "tags", sample: "FIXME" },
  { key: "tagHack", labelKey: "ui.vbide.themes.color.tagHack", group: "tags", sample: "HACK" },
  { key: "tagNote", labelKey: "ui.vbide.themes.color.tagNote", group: "tags", sample: "NOTE" },
];

function systemPrefersLight(): boolean {
  return preferredTheme() === THEME_LIGHT;
}

/**
 * Opens the Color Themes modal (#473). One at a time: reopening focuses the theme selector.
 */
export function openThemeDialog(callbacks: ThemeDialogCallbacks): void {
  if (focusExistingModal("theme-card", "#theme-select")) {
    return;
  }

  let selectedTheme = currentSettings().theme;
  let draft: ResolvedThemeDraft = resolveThemeDraft(
    selectedTheme,
    currentSettings().customThemes,
    systemPrefersLight(),
  );
  let dirty = false;
  let activeTab: EditorTab = "syntax";
  let namePromptMode: "saveAs" | "rename" | null = null;
  let stopSettings = (): void => {};
  let closeThemePicker = (): void => {};

  const { card, dismiss } = openModal({
    backdropId: "theme-backdrop",
    cardId: "theme-card",
    label: uiT("ui.vbide.themes.title"),
    closed: () => {
      closeThemePicker();
      stopSettings();
      if (dirty) {
        callbacks.restoreTheme();
      }
      callbacks.closed?.();
    },
  });

  // Header
  const head = document.createElement("div");
  head.id = "theme-head";
  head.className = "modal-head";

  const title = document.createElement("span");
  title.textContent = uiT("ui.vbide.themes.title");

  const closeBtn = createModalCloseButton({ onClose: dismiss });

  head.append(title, closeBtn);
  card.appendChild(head);

  // Top selector & actions bar
  const topBar = document.createElement("div");
  topBar.className = "theme-topbar";

  const selectWrap = document.createElement("div");
  selectWrap.className = "theme-select-wrap";

  const select = document.createElement("button");
  select.type = "button";
  select.id = "theme-select";
  select.className = "theme-select";
  select.setAttribute("role", "combobox");
  select.setAttribute("aria-haspopup", "listbox");
  select.setAttribute("aria-expanded", "false");
  select.setAttribute("aria-label", uiT("ui.vbide.settings.theme.label"));

  const selectLabel = document.createElement("span");
  selectLabel.className = "theme-select-label";

  const selectPills = document.createElement("span");
  selectPills.className = "theme-select-pills";
  selectPills.setAttribute("aria-hidden", "true");

  const selectChevron = document.createElement("span");
  selectChevron.className = "codicon codicon-chevron-down theme-select-chevron";
  selectChevron.setAttribute("aria-hidden", "true");

  select.append(selectLabel, selectPills, selectChevron);

  const actionsBar = document.createElement("div");
  actionsBar.className = "theme-top-actions";

  const saveBtn = document.createElement("button");
  saveBtn.type = "button";
  saveBtn.className = "modal-button primary theme-action-btn";
  saveBtn.textContent = uiT("ui.vbide.themes.save");

  const saveAsBtn = document.createElement("button");
  saveAsBtn.type = "button";
  saveAsBtn.className = "modal-button theme-action-btn";
  saveAsBtn.textContent = uiT("ui.vbide.themes.saveAs");

  const renameBtn = document.createElement("button");
  renameBtn.type = "button";
  renameBtn.className = "modal-button theme-action-btn";
  renameBtn.textContent = uiT("ui.vbide.themes.rename");

  const deleteBtn = document.createElement("button");
  deleteBtn.type = "button";
  deleteBtn.className = "modal-button danger theme-action-btn";
  deleteBtn.textContent = uiT("ui.vbide.themes.delete");

  actionsBar.append(saveBtn, saveAsBtn, renameBtn, deleteBtn);
  selectWrap.append(select, actionsBar);
  topBar.appendChild(selectWrap);

  // Inline name prompt bar (for Save As / Rename)
  const nameBar = document.createElement("div");
  nameBar.className = "theme-name-bar";
  nameBar.hidden = true;

  const nameInput = document.createElement("input");
  nameInput.type = "text";
  nameInput.className = "theme-name-input";
  nameInput.maxLength = 60;
  nameInput.placeholder = uiT("ui.vbide.themes.namePlaceholder");

  const nameConfirmBtn = document.createElement("button");
  nameConfirmBtn.type = "button";
  nameConfirmBtn.className = "modal-button primary theme-action-btn";
  nameConfirmBtn.textContent = uiT("ui.vbide.themes.save");

  const nameCancelBtn = document.createElement("button");
  nameCancelBtn.type = "button";
  nameCancelBtn.className = "modal-button theme-action-btn";
  nameCancelBtn.textContent = uiT("ui.vbide.confirm.cancel");

  nameBar.append(nameInput, nameConfirmBtn, nameCancelBtn);
  topBar.appendChild(nameBar);
  card.appendChild(topBar);

  // Live VBA preview strip
  const preview = document.createElement("div");
  preview.className = "theme-preview";
  preview.dir = "ltr";
  preview.setAttribute("aria-label", uiT("ui.vbide.themes.previewLabel"));
  card.appendChild(preview);

  // Category tabs (Syntax / Editor & Debug)
  const tabsBar = document.createElement("div");
  tabsBar.className = "theme-tabs";
  tabsBar.setAttribute("role", "tablist");

  const tabButtons = new Map<EditorTab, HTMLButtonElement>();
  const makeTab = (id: EditorTab, label: string): HTMLButtonElement => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "theme-tab";
    btn.setAttribute("role", "tab");
    btn.textContent = label;
    btn.addEventListener("click", () => {
      activeTab = id;
      renderTabs();
      renderControls();
    });
    tabButtons.set(id, btn);
    return btn;
  };
  tabsBar.append(
    makeTab("syntax", uiT("ui.vbide.themes.tab.syntax")),
    makeTab("editor", uiT("ui.vbide.themes.tab.editor")),
    makeTab("badges", uiT("ui.vbide.themes.tab.badges")),
    makeTab("gitTags", uiT("ui.vbide.themes.tab.gitTags")),
  );
  card.appendChild(tabsBar);

  // Scrollable customization controls
  const controlsHost = document.createElement("div");
  controlsHost.className = "theme-controls";
  card.appendChild(controlsHost);

  // Footer
  const foot = document.createElement("div");
  foot.className = "theme-foot";

  const statusText = document.createElement("span");
  statusText.className = "theme-status";

  const footActions = document.createElement("div");
  footActions.className = "theme-foot-actions";

  const resetBtn = document.createElement("button");
  resetBtn.type = "button";
  resetBtn.className = "modal-button theme-action-btn";
  resetBtn.textContent = uiT("ui.vbide.themes.reset");

  const doneBtn = document.createElement("button");
  doneBtn.type = "button";
  doneBtn.className = "modal-button primary theme-action-btn";
  doneBtn.textContent = uiT("ui.vbide.tabs.menuClose");
  doneBtn.addEventListener("click", dismiss);

  footActions.append(resetBtn, doneBtn);
  foot.append(statusText, footActions);
  card.appendChild(foot);

  // --- Rendering helpers ---

  /**
   * Lifts very dark editor backgrounds slightly for the small swatch pills so each dark theme's
   * hue (forest green, royal navy, ember brown, plum, teal, charcoal) stays distinguishable even
   * against a bright light-theme dropdown, while preserving pure #000000 for High Contrast Dark.
   */
  const displayBgForPill = (hex: string): string => {
    const clean = normalizeHexColor(hex, hex);
    const r = parseInt(clean.slice(1, 3), 16) / 255;
    const g = parseInt(clean.slice(3, 5), 16) / 255;
    const b = parseInt(clean.slice(5, 7), 16) / 255;
    const max = Math.max(r, g, b);
    const min = Math.min(r, g, b);
    const l = (max + min) / 2;
    if (l <= 0.005 || l >= 0.35) {
      return clean;
    }
    const d = max - min;
    const s = d === 0 ? 0 : d / (1 - Math.abs(2 * l - 1));
    let h = 0;
    if (d !== 0) {
      if (max === r) h = ((g - b) / d + (g < b ? 6 : 0)) / 6;
      else if (max === g) h = ((b - r) / d + 2) / 6;
      else h = ((r - g) / d + 4) / 6;
    }
    const nextL = Math.min(0.5, 0.26 + l * 0.72);
    const nextS = s > 0.06 ? Math.min(1, s * 1.28) : s;
    const q = nextL < 0.5 ? nextL * (1 + nextS) : nextL + nextS - nextL * nextS;
    const p = 2 * nextL - q;
    const hue2rgb = (t: number): number => {
      const tt = t < 0 ? t + 1 : t > 1 ? t - 1 : t;
      if (tt < 1 / 6) return p + (q - p) * 6 * tt;
      if (tt < 1 / 2) return q;
      if (tt < 2 / 3) return p + (q - p) * (2 / 3 - tt) * 6;
      return p;
    };
    const toHex = (v: number): string =>
      Math.round(Math.max(0, Math.min(255, v * 255)))
        .toString(16)
        .padStart(2, "0");
    return `#${toHex(hue2rgb(h + 1 / 3))}${toHex(hue2rgb(h))}${toHex(hue2rgb(h - 1 / 3))}`;
  };

  const SWATCH_COLUMNS = [
    {
      labelKey: "ui.vbide.themes.swatch.bg",
      pick: (d: ResolvedThemeDraft): string => d.colors.background,
    },
    {
      labelKey: "ui.vbide.themes.swatch.key",
      pick: (d: ResolvedThemeDraft): string => d.tokens.keyword.color,
    },
    {
      labelKey: "ui.vbide.themes.swatch.func",
      pick: (d: ResolvedThemeDraft): string => d.tokens.function.color,
    },
    {
      labelKey: "ui.vbide.themes.swatch.type",
      pick: (d: ResolvedThemeDraft): string => d.tokens.type.color,
    },
    {
      labelKey: "ui.vbide.themes.swatch.text",
      pick: (d: ResolvedThemeDraft): string => d.colors.foreground,
    },
  ] as const;

  interface ThemePickerEntry {
    value: string;
    label: string;
    colors: string[];
  }

  interface ThemePickerSection {
    label: string;
    items: ThemePickerEntry[];
  }

  let pickerSections: ThemePickerSection[] = [];
  let pickerPopup: HTMLDivElement | null = null;
  let pickerOptionEls: HTMLButtonElement[] = [];
  let pickerActiveIndex = -1;
  let pickerCleanup = (): void => {};

  const swatchColorsFor = (
    themeId: string,
    customThemes: Readonly<Record<string, import("./customthemes.js").CustomThemeDefinition>>,
  ): string[] => {
    const resolved = resolveThemeDraft(themeId, customThemes, systemPrefersLight());
    return SWATCH_COLUMNS.map((col) => col.pick(resolved));
  };

  const buildPickerSections = (): ThemePickerSection[] => {
    const customThemes = currentSettings().customThemes;
    const customEntries = Object.entries(customThemes).sort((a, b) =>
      compareLocaleStrings(a[1].name || a[0], b[1].name || b[0]),
    );

    const sections: ThemePickerSection[] = [];
    const makeItem = (value: string, label: string): ThemePickerEntry => ({
      value,
      label,
      colors: swatchColorsFor(value, customThemes),
    });

    if (customEntries.length > 0) {
      sections.push({
        label: uiT("ui.vbide.themes.groupCustom"),
        items: customEntries.map(([slug, def]) =>
          makeItem(`${CUSTOM_THEME_PREFIX}${slug}`, def.name || slug),
        ),
      });
    }

    sections.push({
      label: uiT("ui.vbide.settings.theme.groupWindows"),
      items: [makeItem("system", uiT("ui.vbide.settings.theme.useSystem"))],
    });

    sections.push({
      label: uiT("ui.vbide.settings.theme.groupStandard"),
      items: [
        makeItem("light", uiT("ui.vbide.settings.theme.light")),
        makeItem("dark", uiT("ui.vbide.settings.theme.dark")),
      ],
    });

    const addPaletteSection = (
      label: string,
      groupKind: "color" | "community" | "pair" | "contrast",
    ): void => {
      const items: ThemePickerEntry[] = [];
      if (groupKind === "contrast") {
        items.push(makeItem(CONTRAST_SYSTEM, uiT("ui.vbide.settings.theme.highContrastSystem")));
      }
      for (const palette of PALETTES.filter((p) => p.group === groupKind)) {
        items.push(makeItem(palette.id, palette.label));
      }
      sections.push({ label, items });
    };

    addPaletteSection(uiT("ui.vbide.settings.theme.groupColor"), "color");
    addPaletteSection(uiT("ui.vbide.settings.theme.groupCommunity"), "community");
    addPaletteSection(uiT("ui.vbide.settings.theme.groupPair"), "pair");
    addPaletteSection(uiT("ui.vbide.settings.theme.groupHighContrast"), "contrast");

    return sections;
  };

  const renderTrigger = (): void => {
    const allItems = pickerSections.flatMap((s) => s.items);
    const active = allItems.find((item) => item.value === selectedTheme);
    selectLabel.textContent = active?.label ?? draft.name;
    const colors = SWATCH_COLUMNS.map((col) => col.pick(draft));
    selectPills.replaceChildren(
      ...colors.map((hex, i) => {
        const pill = document.createElement("span");
        pill.dataset.sf = sf("xl-color-pill", "compact");
        pill.style.background = i === 0 ? displayBgForPill(hex) : hex;
        return pill;
      }),
    );
  };

  const setPickerHighlight = (index: number): void => {
    if (pickerOptionEls.length === 0) {
      pickerActiveIndex = -1;
      return;
    }
    const clamped =
      ((index % pickerOptionEls.length) + pickerOptionEls.length) % pickerOptionEls.length;
    pickerActiveIndex = clamped;
    pickerOptionEls.forEach((el, i) => {
      el.classList.toggle("active", i === clamped);
    });
    pickerOptionEls[clamped]?.scrollIntoView({ block: "nearest" });
  };

  closeThemePicker = (): void => {
    pickerCleanup();
    pickerCleanup = (): void => {};
    pickerPopup?.remove();
    pickerPopup = null;
    pickerOptionEls = [];
    pickerActiveIndex = -1;
    select.setAttribute("aria-expanded", "false");
  };

  const applyThemeSelection = (nextTheme: string): void => {
    closeThemePicker();
    closeNameBar();
    selectedTheme = nextTheme;
    draft = resolveThemeDraft(selectedTheme, currentSettings().customThemes, systemPrefersLight());
    dirty = false;
    callbacks.saveSettings({ theme: selectedTheme });
    renderTrigger();
    renderPreview();
    renderControls();
    renderActionState();
    select.focus();
  };

  const openThemePicker = (): void => {
    if (pickerPopup) {
      closeThemePicker();
      return;
    }

    pickerSections = buildPickerSections();
    const popup = document.createElement("div");
    popup.className = "theme-picker-popup";
    popup.dataset.sf = sf("xl-theme-picker");
    popup.setAttribute("role", "listbox");
    popup.setAttribute("aria-label", uiT("ui.vbide.settings.theme.label"));

    // Sticky column header with labels directly above the 5 aligned color pills
    const header = document.createElement("div");
    header.className = "theme-picker-header";
    header.dataset.sf = sfSlot("xl-theme-picker", "@header");
    const nameHead = document.createElement("span");
    nameHead.className = "theme-picker-header-name";
    nameHead.textContent = uiT("ui.vbide.settings.theme.label");
    header.appendChild(nameHead);
    for (const col of SWATCH_COLUMNS) {
      const colHead = document.createElement("span");
      colHead.className = "theme-picker-col-label";
      colHead.textContent = uiT(col.labelKey);
      header.appendChild(colHead);
    }
    const listBody = document.createElement("div");
    listBody.className = "theme-picker-list";
    listBody.dataset.sf = sfSlot("xl-theme-picker", "@list");
    // Place the sticky column header inside the scroll container so it shares the
    // exact inner width (accounting for the scrollbar) with every option row below.
    listBody.appendChild(header);
    const optionEls: HTMLButtonElement[] = [];
    let selectedIdx = 0;

    for (const section of pickerSections) {
      const groupHeading = document.createElement("div");
      groupHeading.className = "theme-picker-group";
      groupHeading.dataset.sf = sfSlot("xl-theme-picker", "@group");
      groupHeading.textContent = section.label;
      listBody.appendChild(groupHeading);

      for (const item of section.items) {
        const idx = optionEls.length;
        const isCurrent = item.value === selectedTheme;
        if (isCurrent) {
          selectedIdx = idx;
        }
        const row = document.createElement("button");
        row.type = "button";
        row.className = "theme-picker-option";
        row.dataset.sf = sfSlot("xl-theme-picker", "@option");
        row.setAttribute("role", "option");
        row.setAttribute("aria-selected", String(isCurrent));
        row.dataset.value = item.value;

        const nameCell = document.createElement("span");
        nameCell.className = "theme-picker-option-name";
        const check = document.createElement("span");
        check.className = isCurrent
          ? "codicon codicon-check theme-picker-check"
          : "theme-picker-check";
        check.setAttribute("aria-hidden", "true");
        const labelSpan = document.createElement("span");
        labelSpan.className = "theme-picker-option-label";
        labelSpan.textContent = item.label;
        nameCell.append(check, labelSpan);
        row.appendChild(nameCell);

        for (let i = 0; i < item.colors.length; i++) {
          const pill = document.createElement("span");
          pill.dataset.sf = sf("xl-color-pill");
          pill.style.background = i === 0 ? displayBgForPill(item.colors[i]!) : item.colors[i]!;
          pill.title = `${uiT(SWATCH_COLUMNS[i]!.labelKey)}: ${item.colors[i]!}`;
          row.appendChild(pill);
        }

        row.addEventListener("mouseenter", () => setPickerHighlight(idx));
        row.addEventListener("click", (e) => {
          e.stopPropagation();
          applyThemeSelection(item.value);
        });

        optionEls.push(row);
        listBody.appendChild(row);
      }
    }

    popup.appendChild(listBody);
    document.body.appendChild(popup);
    pickerPopup = popup;
    pickerOptionEls = optionEls;
    select.setAttribute("aria-expanded", "true");

    const placePopup = (): void => {
      const anchorRect = select.getBoundingClientRect();
      const targetWidth = Math.max(Math.round(anchorRect.width), 430);
      popup.style.minWidth = `${targetWidth}px`;
      const measured = popup.getBoundingClientRect();
      const coords = positionAnchoredPopup(
        anchorRect,
        {
          width: Math.max(measured.width, targetWidth),
          height: Math.min(measured.height || 440, 440),
        },
        { width: window.innerWidth, height: window.innerHeight },
        {
          align: "start",
          rtl: document.documentElement.dir === "rtl",
          margin: 8,
          gap: 4,
          minHeight: 160,
        },
      );
      popup.style.left = `${Math.round(coords.left)}px`;
      popup.style.top = `${Math.round(coords.top)}px`;
      if (coords.maxHeight !== undefined) {
        popup.style.maxHeight = `${Math.round(coords.maxHeight)}px`;
      }
    };

    placePopup();
    setPickerHighlight(selectedIdx);

    const onPointerDown = (event: PointerEvent): void => {
      const target = event.target as Node | null;
      if (!target) return;
      if (popup.contains(target) || select.contains(target)) return;
      closeThemePicker();
    };
    const onKeyDown = (event: KeyboardEvent): void => {
      if (isImeComposing(event)) {
        return;
      }
      if (event.key === "Escape") {
        event.preventDefault();
        event.stopPropagation();
        closeThemePicker();
        select.focus();
      } else if (event.key === "ArrowDown") {
        event.preventDefault();
        event.stopPropagation();
        setPickerHighlight(pickerActiveIndex + 1);
      } else if (event.key === "ArrowUp") {
        event.preventDefault();
        event.stopPropagation();
        setPickerHighlight(pickerActiveIndex - 1);
      } else if (event.key === "Home") {
        event.preventDefault();
        event.stopPropagation();
        setPickerHighlight(0);
      } else if (event.key === "End") {
        event.preventDefault();
        event.stopPropagation();
        setPickerHighlight(pickerOptionEls.length - 1);
      } else if (event.key === "Enter" || event.key === " ") {
        event.preventDefault();
        event.stopPropagation();
        const chosen = pickerOptionEls[pickerActiveIndex]?.dataset.value;
        if (chosen) {
          applyThemeSelection(chosen);
        }
      }
    };
    const onResize = (): void => {
      if (!pickerPopup) return;
      placePopup();
    };

    document.addEventListener("pointerdown", onPointerDown, true);
    document.addEventListener("keydown", onKeyDown, true);
    window.addEventListener("resize", onResize);
    pickerCleanup = (): void => {
      document.removeEventListener("pointerdown", onPointerDown, true);
      document.removeEventListener("keydown", onKeyDown, true);
      window.removeEventListener("resize", onResize);
    };
  };

  const renderSelectOptions = (): void => {
    pickerSections = buildPickerSections();
    renderTrigger();
  };

  const renderPreview = (): void => {
    preview.style.background = draft.colors.background;
    preview.style.color = draft.colors.foreground;

    const tok = (key: CustomTokenKey, text: string): HTMLSpanElement => {
      const span = document.createElement("span");
      const style = draft.tokens[key];
      span.style.color = style.color;
      if (style.bold) span.classList.add("theme-tok-bold");
      if (style.italic) span.classList.add("theme-tok-italic");
      span.textContent = text;
      return span;
    };

    const makeLine = (
      num: number,
      nodes: (Node | string)[],
      opts: {
        breakpoint?: boolean;
        execution?: boolean;
        active?: boolean;
        indentLevel?: number;
        activeIndent?: boolean;
      } = {},
    ): HTMLDivElement => {
      const row = document.createElement("div");
      row.className = "theme-preview-line";
      if (opts.execution) {
        row.style.background = hexToRgba(
          draft.colors.executionLine,
          draft.base === "light" ? 0.28 : 0.2,
        );
      } else if (opts.active) {
        row.style.background = draft.colors.lineHighlight;
      }

      const gutter = document.createElement("span");
      gutter.className = "theme-preview-gutter";
      gutter.style.color = opts.active ? draft.colors.foreground : draft.colors.lineNumber;

      if (opts.breakpoint) {
        const dot = document.createElement("span");
        dot.className = "theme-preview-bp";
        dot.style.background = draft.colors.breakpoint;
        gutter.appendChild(dot);
      }

      const numSpan = document.createElement("span");
      numSpan.textContent = String(num);
      gutter.appendChild(numSpan);

      const code = document.createElement("span");
      code.className = "theme-preview-code";

      if (opts.indentLevel && opts.indentLevel > 0) {
        for (let i = 0; i < opts.indentLevel; i++) {
          const guide = document.createElement("span");
          guide.className = "theme-preview-indent";
          const isInnerActive = opts.activeIndent === true && i === opts.indentLevel - 1;
          guide.style.borderLeftColor = isInnerActive
            ? draft.colors.indentGuideActive
            : draft.colors.indentGuide;
          code.appendChild(guide);
        }
      }

      for (const n of nodes) {
        code.append(n);
      }

      row.append(gutter, code);
      return row;
    };

    const selSpan = document.createElement("span");
    selSpan.className = "theme-preview-sel";
    selSpan.style.background = draft.colors.selection;
    selSpan.appendChild(tok("identifier", "total"));

    const caret = document.createElement("span");
    caret.className = "theme-preview-caret";
    caret.style.background = draft.colors.cursor;

    const codeLensRow = document.createElement("div");
    codeLensRow.className = "theme-preview-line";
    const codeLensGutter = document.createElement("span");
    codeLensGutter.className = "theme-preview-gutter";
    const codeLensText = document.createElement("span");
    codeLensText.className = "theme-preview-code theme-preview-codelens";
    codeLensText.style.color = draft.colors.codeLens;
    codeLensText.textContent = uiT("ui.vbide.lens.referencesMany", { count: 2 });
    codeLensRow.append(codeLensGutter, codeLensText);

    const statusStrip = document.createElement("div");
    statusStrip.className = "theme-preview-status";

    const badgeSamples: readonly [CustomColorKey, string][] = [
      ["badgeError", "3"],
      ["badgeWarn", "2"],
      ["badgeInfo", "7"],
      ["badgeDebug", "1"],
      ["badgeSuccess", "4"],
    ];
    for (const [key, sample] of badgeSamples) {
      const pill = document.createElement("span");
      pill.className = "tab-badge theme-preview-badge";
      pill.style.background = draft.colors[key];
      pill.style.color = readableBadgeForeground(draft.colors[key]);
      pill.textContent = sample;
      statusStrip.appendChild(pill);
    }

    const statusSep = document.createElement("span");
    statusSep.className = "theme-preview-status-sep";
    statusSep.setAttribute("aria-hidden", "true");
    statusStrip.appendChild(statusSep);

    const statusIcons: readonly [CustomColorKey, string][] = [
      ["error", "codicon-error"],
      ["warning", "codicon-warning"],
      ["info", "codicon-info"],
      ["success", "codicon-pass"],
    ];
    for (const [key, iconClass] of statusIcons) {
      const icon = document.createElement("span");
      icon.className = `codicon ${iconClass} theme-preview-status-icon`;
      icon.style.color = draft.colors[key];
      icon.setAttribute("aria-hidden", "true");
      statusStrip.appendChild(icon);
    }

    const gitSep = document.createElement("span");
    gitSep.className = "theme-preview-status-sep";
    gitSep.setAttribute("aria-hidden", "true");
    statusStrip.appendChild(gitSep);

    const gitSamples: readonly [CustomColorKey, string][] = [
      ["gitAdded", "A"],
      ["gitModified", "M"],
      ["gitDeleted", "D"],
      ["gitConflict", "!"],
    ];
    for (const [key, glyph] of gitSamples) {
      const marker = document.createElement("span");
      marker.className = "theme-preview-git";
      marker.style.color = draft.colors[key];
      marker.textContent = glyph;
      statusStrip.appendChild(marker);
    }

    const tagSep = document.createElement("span");
    tagSep.className = "theme-preview-status-sep";
    tagSep.setAttribute("aria-hidden", "true");
    statusStrip.appendChild(tagSep);

    const tagSamples: readonly [CustomColorKey, string][] = [
      ["tagTodo", "TODO"],
      ["tagBug", "BUG"],
      ["tagFixme", "FIXME"],
      ["tagHack", "HACK"],
      ["tagNote", "NOTE"],
    ];
    for (const [key, label] of tagSamples) {
      const pill = document.createElement("span");
      pill.className = "theme-preview-tag";
      pill.style.color = draft.colors[key];
      pill.style.background = hexToRgba(draft.colors[key], 0.16);
      pill.textContent = label;
      statusStrip.appendChild(pill);
    }

    const todoTag = document.createElement("span");
    todoTag.className = "theme-tok-bold";
    todoTag.style.color = draft.colors.tagTodo;
    todoTag.textContent = "TODO";

    preview.replaceChildren(
      makeLine(1, [
        tok("comment", "' "),
        todoTag,
        tok("comment", ": Summarize values on the active sheet"),
      ]),
      codeLensRow,
      makeLine(2, [
        tok("keyword", "Public Sub "),
        tok("function", "Summarize"),
        tok("operator", "("),
        tok("keyword", "ByVal "),
        tok("identifier", "ws "),
        tok("keyword", "As "),
        tok("type", "Worksheet"),
        tok("operator", ")"),
      ]),
      makeLine(
        3,
        [
          tok("keyword", "Dim "),
          tok("identifier", "i "),
          tok("keyword", "As "),
          tok("type", "Long"),
          tok("operator", ", "),
          tok("identifier", "total "),
          tok("keyword", "As "),
          tok("type", "Double"),
        ],
        { breakpoint: true, indentLevel: 1 },
      ),
      makeLine(
        4,
        [
          tok("keyword", "For "),
          tok("identifier", "i "),
          tok("operator", "= "),
          tok("number", "1 "),
          tok("keyword", "To "),
          tok("identifier", "ws"),
          tok("operator", "."),
          tok("hostName", "Rows"),
          tok("operator", "."),
          tok("hostName", "Count"),
        ],
        { indentLevel: 1 },
      ),
      makeLine(
        5,
        [
          selSpan,
          tok("operator", " = "),
          tok("identifier", "total "),
          tok("operator", "+ "),
          tok("function", "CDbl"),
          tok("operator", "("),
          tok("identifier", "ws"),
          tok("operator", "."),
          tok("hostName", "Cells"),
          tok("operator", "("),
          tok("identifier", "i"),
          tok("operator", ", "),
          tok("number", "1"),
          tok("operator", ")."),
          tok("hostName", "Value"),
          tok("operator", ")"),
        ],
        { execution: true, indentLevel: 2, activeIndent: true },
      ),
      makeLine(
        6,
        [
          tok("function", "MsgBox "),
          tok("string", '"Total: "'),
          tok("operator", " & "),
          tok("identifier", "total "),
          tok("operator", "& "),
          tok("constant", "vbCrLf"),
          tok("operator", ", "),
          tok("hostName", "xlInformation"),
          caret,
        ],
        { active: true, indentLevel: 2, activeIndent: true },
      ),
      makeLine(7, [tok("keyword", "Next "), tok("identifier", "i")], { indentLevel: 1 }),
      makeLine(8, [tok("keyword", "End Sub")]),
      statusStrip,
    );
  };

  const renderTabs = (): void => {
    for (const [id, btn] of tabButtons) {
      const active = id === activeTab;
      btn.classList.toggle("active", active);
      btn.setAttribute("aria-selected", String(active));
    }
  };

  const renderActionState = (): void => {
    const isCustom =
      customThemeSlugOf(selectedTheme) !== null &&
      Object.prototype.hasOwnProperty.call(
        currentSettings().customThemes,
        customThemeSlugOf(selectedTheme)!,
      );
    saveBtn.hidden = !isCustom;
    saveBtn.disabled = !dirty;
    renameBtn.hidden = !isCustom;
    deleteBtn.hidden = !isCustom;
    resetBtn.hidden = !dirty;

    if (dirty && !isCustom) {
      statusText.textContent = uiT("ui.vbide.themes.statusBuiltInModified");
    } else if (dirty) {
      statusText.textContent = uiT("ui.vbide.themes.statusUnsaved");
    } else if (isCustom) {
      statusText.textContent = uiT("ui.vbide.themes.statusCustom");
    } else {
      statusText.textContent = uiT("ui.vbide.themes.statusBuiltIn");
    }
  };

  const markDirtyAndPreview = (): void => {
    dirty = true;
    renderTrigger();
    renderPreview();
    renderActionState();
    applyPreviewTheme(draft);
  };

  const buildColorControl = (
    labelText: string,
    currentHex: string,
    onChange: (hex: string) => void,
    extras?: HTMLElement[],
  ): HTMLDivElement => {
    const row = document.createElement("div");
    row.className = "theme-color-row";

    const label = document.createElement("span");
    label.className = "theme-color-label";
    label.textContent = labelText;

    const right = document.createElement("div");
    right.className = "theme-color-inputs";

    const swatch = document.createElement("input");
    swatch.type = "color";
    swatch.className = "theme-swatch";
    swatch.value = normalizeHexColor(currentHex, "#d4d4d4");
    swatch.setAttribute("aria-label", labelText);

    const hexInput = document.createElement("input");
    hexInput.type = "text";
    hexInput.className = "theme-hex-input";
    hexInput.dir = "ltr";
    hexInput.maxLength = 7;
    hexInput.value = swatch.value;
    hexInput.setAttribute("aria-label", uiT("ui.vbide.theme.hexAria", { label: labelText }));

    swatch.addEventListener("input", () => {
      const normalized = normalizeHexColor(swatch.value, swatch.value);
      hexInput.value = normalized;
      onChange(normalized);
    });

    hexInput.addEventListener("change", () => {
      const raw = hexInput.value.trim();
      const withHash = raw.startsWith("#") ? raw : `#${raw}`;
      const normalized = normalizeHexColor(withHash, swatch.value);
      swatch.value = normalized;
      hexInput.value = normalized;
      onChange(normalized);
    });

    right.append(swatch, hexInput);
    if (extras) {
      for (const el of extras) {
        right.appendChild(el);
      }
    }

    row.append(label, right);
    return row;
  };

  const renderControls = (): void => {
    controlsHost.replaceChildren();

    if (activeTab === "syntax") {
      const grid = document.createElement("div");
      grid.className = "theme-grid";

      for (const spec of TOKEN_ROWS) {
        const style = draft.tokens[spec.key];

        const boldBtn = document.createElement("button");
        boldBtn.type = "button";
        boldBtn.className = "theme-style-btn theme-style-bold" + (style.bold ? " active" : "");
        boldBtn.textContent = "B";
        boldBtn.title = uiT("ui.vbide.themes.bold");
        boldBtn.setAttribute("aria-label", `${uiT(spec.labelKey)} ${uiT("ui.vbide.themes.bold")}`);
        boldBtn.setAttribute("aria-pressed", String(style.bold));
        boldBtn.addEventListener("click", () => {
          style.bold = !style.bold;
          boldBtn.classList.toggle("active", style.bold);
          boldBtn.setAttribute("aria-pressed", String(style.bold));
          markDirtyAndPreview();
        });

        const italicBtn = document.createElement("button");
        italicBtn.type = "button";
        italicBtn.className =
          "theme-style-btn theme-style-italic" + (style.italic ? " active" : "");
        italicBtn.textContent = "I";
        italicBtn.title = uiT("ui.vbide.themes.italic");
        italicBtn.setAttribute(
          "aria-label",
          `${uiT(spec.labelKey)} ${uiT("ui.vbide.themes.italic")}`,
        );
        italicBtn.setAttribute("aria-pressed", String(style.italic));
        italicBtn.addEventListener("click", () => {
          style.italic = !style.italic;
          italicBtn.classList.toggle("active", style.italic);
          italicBtn.setAttribute("aria-pressed", String(style.italic));
          markDirtyAndPreview();
        });

        grid.appendChild(
          buildColorControl(
            uiT(spec.labelKey),
            style.color,
            (hex) => {
              style.color = hex;
              markDirtyAndPreview();
            },
            [boldBtn, italicBtn],
          ),
        );
      }

      controlsHost.appendChild(grid);
      return;
    }

    const addSection = (headingKey: string): HTMLDivElement => {
      const h = document.createElement("div");
      h.dataset.sf = sf("xl-section-head");
      h.className = "theme-section-head";
      h.textContent = uiT(headingKey);
      controlsHost.appendChild(h);
      const grid = document.createElement("div");
      grid.className = "theme-grid";
      controlsHost.appendChild(grid);
      return grid;
    };

    if (activeTab === "badges") {
      const badgesGrid = addSection("ui.vbide.themes.sectionBadges");
      for (const spec of COLOR_ROWS.filter((c) => c.group === "badges")) {
        const sample = document.createElement("span");
        sample.className = "tab-badge";
        sample.setAttribute("aria-hidden", "true");
        sample.textContent = "3";
        const syncSample = (hex: string): void => {
          sample.style.background = hex;
          sample.style.color = readableBadgeForeground(hex);
        };
        syncSample(draft.colors[spec.key]);
        badgesGrid.appendChild(
          buildColorControl(
            uiT(spec.labelKey),
            draft.colors[spec.key],
            (hex) => {
              draft.colors[spec.key] = hex;
              syncSample(hex);
              markDirtyAndPreview();
            },
            [sample],
          ),
        );
      }

      const statusGrid = addSection("ui.vbide.themes.sectionStatus");
      for (const spec of COLOR_ROWS.filter((c) => c.group === "status")) {
        statusGrid.appendChild(
          buildColorControl(uiT(spec.labelKey), draft.colors[spec.key], (hex) => {
            draft.colors[spec.key] = hex;
            markDirtyAndPreview();
          }),
        );
      }
      return;
    }

    if (activeTab === "gitTags") {
      const gitGrid = addSection("ui.vbide.themes.sectionGit");
      for (const spec of COLOR_ROWS.filter((c) => c.group === "git")) {
        const sample = document.createElement("span");
        sample.className = "theme-preview-git";
        sample.setAttribute("aria-hidden", "true");
        sample.textContent = spec.sample ?? "";
        const syncSample = (hex: string): void => {
          sample.style.color = hex;
        };
        syncSample(draft.colors[spec.key]);
        gitGrid.appendChild(
          buildColorControl(
            uiT(spec.labelKey),
            draft.colors[spec.key],
            (hex) => {
              draft.colors[spec.key] = hex;
              syncSample(hex);
              markDirtyAndPreview();
            },
            [sample],
          ),
        );
      }

      const tagsGrid = addSection("ui.vbide.themes.sectionCommentTags");
      for (const spec of COLOR_ROWS.filter((c) => c.group === "tags")) {
        const sample = document.createElement("span");
        sample.className = "theme-preview-tag";
        sample.setAttribute("aria-hidden", "true");
        sample.textContent = spec.sample ?? "";
        const syncSample = (hex: string): void => {
          sample.style.color = hex;
          sample.style.background = hexToRgba(hex, 0.16);
        };
        syncSample(draft.colors[spec.key]);
        tagsGrid.appendChild(
          buildColorControl(
            uiT(spec.labelKey),
            draft.colors[spec.key],
            (hex) => {
              draft.colors[spec.key] = hex;
              syncSample(hex);
              markDirtyAndPreview();
            },
            [sample],
          ),
        );
      }
      return;
    }

    // Editor & Debug tab
    const baseGrid = addSection("ui.vbide.themes.sectionBase");
    baseGrid.appendChild(
      buildColorControl(uiT("ui.vbide.themes.accent"), draft.accent, (hex) => {
        draft.accent = hex;
        markDirtyAndPreview();
      }),
    );

    // High-contrast borders toggle (dark/light chrome is derived automatically from Background).
    const hcRow = document.createElement("label");
    hcRow.className = "theme-color-row theme-check-row";
    const hcLabel = document.createElement("span");
    hcLabel.className = "theme-color-label";
    hcLabel.textContent = uiT("ui.vbide.settings.theme.groupHighContrast");
    const hcCheck = document.createElement("input");
    hcCheck.type = "checkbox";
    hcCheck.checked = draft.highContrast;
    hcCheck.addEventListener("change", () => {
      draft.highContrast = hcCheck.checked;
      markDirtyAndPreview();
    });
    hcRow.append(hcLabel, hcCheck);
    baseGrid.appendChild(hcRow);

    const surfaceGrid = addSection("ui.vbide.themes.sectionSurface");
    for (const spec of COLOR_ROWS.filter((c) => c.group === "surface")) {
      surfaceGrid.appendChild(
        buildColorControl(uiT(spec.labelKey), draft.colors[spec.key], (hex) => {
          draft.colors[spec.key] = hex;
          if (spec.key === "background") {
            draft.base = isLightBackground(hex) ? "light" : "dark";
          }
          markDirtyAndPreview();
        }),
      );
    }

    const debugGrid = addSection("ui.vbide.themes.sectionDebug");
    for (const spec of COLOR_ROWS.filter((c) => c.group === "debug")) {
      debugGrid.appendChild(
        buildColorControl(uiT(spec.labelKey), draft.colors[spec.key], (hex) => {
          draft.colors[spec.key] = hex;
          markDirtyAndPreview();
        }),
      );
    }

    const guidesGrid = addSection("ui.vbide.themes.sectionGuides");
    for (const spec of COLOR_ROWS.filter((c) => c.group === "guides")) {
      guidesGrid.appendChild(
        buildColorControl(uiT(spec.labelKey), draft.colors[spec.key], (hex) => {
          draft.colors[spec.key] = hex;
          markDirtyAndPreview();
        }),
      );
    }
  };

  // --- Actions ---

  const closeNameBar = (): void => {
    namePromptMode = null;
    nameBar.hidden = true;
  };

  const openNameBar = (mode: "saveAs" | "rename", initial: string): void => {
    namePromptMode = mode;
    nameInput.value = initial;
    nameBar.hidden = false;
    nameInput.focus();
    nameInput.select();
  };

  const commitNameBar = (): void => {
    const rawName = nameInput.value.trim();
    if (rawName.length === 0 || namePromptMode === null) {
      return;
    }

    const existingThemes = { ...currentSettings().customThemes };
    if (namePromptMode === "saveAs") {
      const slug = slugifyThemeName(rawName, existingThemes);
      draft.name = rawName;
      existingThemes[slug] = draftToCustomThemeDefinition(draft);
      selectedTheme = `${CUSTOM_THEME_PREFIX}${slug}`;
      dirty = false;
      closeNameBar();
      callbacks.saveSettings({ customThemes: existingThemes, theme: selectedTheme });
      return;
    }

    // Rename active custom theme
    const slug = customThemeSlugOf(selectedTheme);
    if (slug && Object.prototype.hasOwnProperty.call(existingThemes, slug)) {
      draft.name = rawName;
      existingThemes[slug] = draftToCustomThemeDefinition(draft);
      dirty = false;
      closeNameBar();
      callbacks.saveSettings({ customThemes: existingThemes, theme: selectedTheme });
    }
  };

  select.addEventListener("click", () => {
    openThemePicker();
  });
  select.addEventListener("keydown", (event) => {
    if (
      !pickerPopup &&
      (event.key === "ArrowDown" ||
        event.key === "ArrowUp" ||
        event.key === "Enter" ||
        event.key === " ")
    ) {
      event.preventDefault();
      openThemePicker();
    }
  });

  saveBtn.addEventListener("click", () => {
    const slug = customThemeSlugOf(selectedTheme);
    if (!slug) return;
    const existingThemes = { ...currentSettings().customThemes };
    if (!Object.prototype.hasOwnProperty.call(existingThemes, slug)) return;
    existingThemes[slug] = draftToCustomThemeDefinition(draft);
    dirty = false;
    callbacks.saveSettings({ customThemes: existingThemes, theme: selectedTheme });
  });

  saveAsBtn.addEventListener("click", () => {
    const suggested = customThemeSlugOf(selectedTheme)
      ? `${draft.name} Copy`
      : `${draft.name} Custom`;
    openNameBar("saveAs", suggested);
  });

  renameBtn.addEventListener("click", () => {
    openNameBar("rename", draft.name);
  });

  deleteBtn.addEventListener("click", () => {
    const slug = customThemeSlugOf(selectedTheme);
    if (!slug) return;
    const existingThemes = { ...currentSettings().customThemes };
    if (!Object.prototype.hasOwnProperty.call(existingThemes, slug)) return;
    delete existingThemes[slug];
    selectedTheme = "system";
    draft = resolveThemeDraft(selectedTheme, existingThemes, systemPrefersLight());
    dirty = false;
    closeNameBar();
    callbacks.saveSettings({ customThemes: existingThemes, theme: selectedTheme });
  });

  resetBtn.addEventListener("click", () => {
    draft = resolveThemeDraft(selectedTheme, currentSettings().customThemes, systemPrefersLight());
    dirty = false;
    callbacks.restoreTheme();
    renderTrigger();
    renderPreview();
    renderControls();
    renderActionState();
  });

  nameConfirmBtn.addEventListener("click", commitNameBar);
  nameCancelBtn.addEventListener("click", closeNameBar);
  nameInput.addEventListener("keydown", (event) => {
    if (isImeComposing(event)) {
      return;
    }
    if (event.key === "Enter") {
      event.preventDefault();
      commitNameBar();
    } else if (event.key === "Escape") {
      event.preventDefault();
      event.stopPropagation();
      closeNameBar();
    }
  });

  stopSettings = onSettingsApplied((settings) => {
    if (!dirty) {
      selectedTheme = settings.theme;
      draft = resolveThemeDraft(selectedTheme, settings.customThemes, systemPrefersLight());
      renderSelectOptions();
      renderPreview();
      renderControls();
      renderActionState();
    } else {
      renderSelectOptions();
    }
  });

  renderSelectOptions();
  renderTabs();
  renderPreview();
  renderControls();
  renderActionState();
  select.focus();
}
