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
  normalizeHexColor,
  resolveThemeDraft,
  slugifyThemeName,
  type CustomColorKey,
  type CustomTokenKey,
  type ResolvedThemeDraft,
} from "./customthemes.js";
import "./i18nCatalog.js";
import { uiT } from "./i18n.js";
import { openModal } from "./modal.js";
import { CONTRAST_SYSTEM, PALETTES } from "./palettes.js";
import { currentSettings, onSettingsApplied, type EditorSettings } from "./settings.js";
import { applyPreviewTheme, preferredTheme, THEME_LIGHT } from "./theme.js";

export interface ThemeDialogCallbacks {
  saveSettings: (patch: Partial<EditorSettings>) => void;
  restoreTheme: () => void;
  closed?: () => void;
}

type EditorTab = "syntax" | "editor";

interface TokenRowSpec {
  key: CustomTokenKey;
  labelKey: string;
}

interface ColorRowSpec {
  key: CustomColorKey;
  labelKey: string;
  group: "surface" | "debug" | "guides";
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
  { key: "cursor", labelKey: "ui.vbide.themes.color.cursor", group: "surface" },
  { key: "selection", labelKey: "ui.vbide.themes.color.selection", group: "debug" },
  { key: "lineHighlight", labelKey: "ui.vbide.themes.color.lineHighlight", group: "debug" },
  { key: "executionLine", labelKey: "ui.vbide.themes.color.executionLine", group: "debug" },
  { key: "breakpoint", labelKey: "ui.vbide.themes.color.breakpoint", group: "debug" },
  { key: "indentGuide", labelKey: "ui.vbide.themes.color.indentGuide", group: "guides" },
  { key: "indentGuideActive", labelKey: "ui.vbide.themes.color.indentGuideActive", group: "guides" },
];

function systemPrefersLight(): boolean {
  return preferredTheme() === THEME_LIGHT;
}

function hexToRgba(hex: string, alpha: number): string {
  const clean = normalizeHexColor(hex, "#ffd24a").slice(1);
  const r = Number.parseInt(clean.slice(0, 2), 16);
  const g = Number.parseInt(clean.slice(2, 4), 16);
  const b = Number.parseInt(clean.slice(4, 6), 16);
  return `rgba(${r}, ${g}, ${b}, ${alpha})`;
}

/**
 * Opens the Color Themes modal (#473). One at a time: reopening focuses the theme selector.
 */
export function openThemeDialog(callbacks: ThemeDialogCallbacks): void {
  const existing = document.getElementById("theme-card");
  if (existing) {
    existing.querySelector<HTMLElement>("#theme-select")?.focus();
    return;
  }

  let selectedTheme = currentSettings().theme;
  let draft: ResolvedThemeDraft = resolveThemeDraft(selectedTheme, currentSettings().customThemes, systemPrefersLight());
  let dirty = false;
  let activeTab: EditorTab = "syntax";
  let namePromptMode: "saveAs" | "rename" | null = null;
  let stopSettings = (): void => {};

  const { card, dismiss } = openModal({
    backdropId: "theme-backdrop",
    cardId: "theme-card",
    label: uiT("ui.vbide.themes.title"),
    closed: () => {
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

  const closeBtn = document.createElement("button");
  closeBtn.type = "button";
  closeBtn.className = "modal-close";
  closeBtn.setAttribute("aria-label", uiT("ui.vbide.tabs.menuClose"));
  closeBtn.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';
  closeBtn.addEventListener("click", dismiss);

  head.append(title, closeBtn);
  card.appendChild(head);

  // Top selector & actions bar
  const topBar = document.createElement("div");
  topBar.className = "theme-topbar";

  const selectWrap = document.createElement("div");
  selectWrap.className = "theme-select-wrap";

  const select = document.createElement("select");
  select.id = "theme-select";
  select.className = "theme-select";
  select.setAttribute("aria-label", uiT("ui.vbide.settings.theme.label"));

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

  const renderSelectOptions = (): void => {
    const customThemes = currentSettings().customThemes;
    const customEntries = Object.entries(customThemes)
      .sort((a, b) => (a[1].name || a[0]).localeCompare(b[1].name || b[0], undefined, { sensitivity: "base" }));

    select.replaceChildren();

    const addOption = (parent: HTMLElement, value: string, label: string): void => {
      const opt = document.createElement("option");
      opt.value = value;
      opt.textContent = label;
      parent.appendChild(opt);
    };

    if (customEntries.length > 0) {
      const group = document.createElement("optgroup");
      group.label = uiT("ui.vbide.themes.groupCustom");
      for (const [slug, def] of customEntries) {
        addOption(group, `${CUSTOM_THEME_PREFIX}${slug}`, def.name || slug);
      }
      select.appendChild(group);
    }

    const winGroup = document.createElement("optgroup");
    winGroup.label = uiT("ui.vbide.settings.theme.groupWindows");
    addOption(winGroup, "system", uiT("ui.vbide.settings.theme.useSystem"));
    select.appendChild(winGroup);

    const stdGroup = document.createElement("optgroup");
    stdGroup.label = uiT("ui.vbide.settings.theme.groupStandard");
    addOption(stdGroup, "light", uiT("ui.vbide.settings.theme.light"));
    addOption(stdGroup, "dark", uiT("ui.vbide.settings.theme.dark"));
    select.appendChild(stdGroup);

    const addPaletteGroup = (label: string, groupKind: "color" | "pair" | "contrast"): void => {
      const group = document.createElement("optgroup");
      group.label = label;
      if (groupKind === "contrast") {
        addOption(group, CONTRAST_SYSTEM, uiT("ui.vbide.settings.theme.highContrastSystem"));
      }
      for (const palette of PALETTES.filter((p) => p.group === groupKind)) {
        addOption(group, palette.id, palette.label);
      }
      select.appendChild(group);
    };

    addPaletteGroup(uiT("ui.vbide.settings.theme.groupColor"), "color");
    addPaletteGroup(uiT("ui.vbide.settings.theme.groupPair"), "pair");
    addPaletteGroup(uiT("ui.vbide.settings.theme.groupHighContrast"), "contrast");

    select.value = selectedTheme;
  };

  const renderPreview = (): void => {
    preview.style.background = draft.colors.background;
    preview.style.color = draft.colors.foreground;

    const tok = (key: CustomTokenKey, text: string): HTMLSpanElement => {
      const span = document.createElement("span");
      const style = draft.tokens[key];
      span.style.color = style.color;
      if (style.bold) span.style.fontWeight = "700";
      if (style.italic) span.style.fontStyle = "italic";
      span.textContent = text;
      return span;
    };

    const makeLine = (
      num: number,
      nodes: (Node | string)[],
      opts: { breakpoint?: boolean; execution?: boolean; active?: boolean; indentLevel?: number; activeIndent?: boolean } = {},
    ): HTMLDivElement => {
      const row = document.createElement("div");
      row.className = "theme-preview-line";
      if (opts.execution) {
        row.style.background = hexToRgba(draft.colors.executionLine, draft.base === "light" ? 0.28 : 0.2);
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
      numSpan.className = "theme-preview-num";
      numSpan.textContent = String(num);
      gutter.appendChild(numSpan);

      const code = document.createElement("span");
      code.className = "theme-preview-code";

      if (opts.indentLevel && opts.indentLevel > 0) {
        for (let i = 0; i < opts.indentLevel; i++) {
          const guide = document.createElement("span");
          guide.className = "theme-preview-indent";
          const isInnerActive = opts.activeIndent === true && i === opts.indentLevel - 1;
          guide.style.borderLeftColor = isInnerActive ? draft.colors.indentGuideActive : draft.colors.indentGuide;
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

    preview.replaceChildren(
      makeLine(1, [tok("comment", "' Summarize values on the active sheet")]),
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
      makeLine(3, [
        tok("keyword", "Dim "),
        tok("identifier", "i "),
        tok("keyword", "As "),
        tok("type", "Long"),
        tok("operator", ", "),
        tok("identifier", "total "),
        tok("keyword", "As "),
        tok("type", "Double"),
      ], { breakpoint: true, indentLevel: 1 }),
      makeLine(4, [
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
      ], { indentLevel: 1 }),
      makeLine(5, [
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
      ], { execution: true, indentLevel: 2, activeIndent: true }),
      makeLine(6, [
        tok("function", "MsgBox "),
        tok("string", "\"Total: \""),
        tok("operator", " & "),
        tok("identifier", "total "),
        tok("operator", "& "),
        tok("constant", "vbCrLf"),
        tok("operator", ", "),
        tok("hostName", "xlInformation"),
        caret,
      ], { active: true, indentLevel: 2, activeIndent: true }),
      makeLine(7, [tok("keyword", "Next "), tok("identifier", "i")], { indentLevel: 1 }),
      makeLine(8, [tok("keyword", "End Sub")]),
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
    const isCustom = customThemeSlugOf(selectedTheme) !== null
      && Object.prototype.hasOwnProperty.call(currentSettings().customThemes, customThemeSlugOf(selectedTheme)!);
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
    hexInput.setAttribute("aria-label", `${labelText} hex`);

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
        boldBtn.className = "theme-style-btn" + (style.bold ? " active" : "");
        boldBtn.textContent = "B";
        boldBtn.title = uiT("ui.vbide.themes.bold");
        boldBtn.setAttribute("aria-label", `${uiT(spec.labelKey)} ${uiT("ui.vbide.themes.bold")}`);
        boldBtn.setAttribute("aria-pressed", String(style.bold));
        boldBtn.style.fontWeight = "700";
        boldBtn.addEventListener("click", () => {
          style.bold = !style.bold;
          boldBtn.classList.toggle("active", style.bold);
          boldBtn.setAttribute("aria-pressed", String(style.bold));
          markDirtyAndPreview();
        });

        const italicBtn = document.createElement("button");
        italicBtn.type = "button";
        italicBtn.className = "theme-style-btn" + (style.italic ? " active" : "");
        italicBtn.textContent = "I";
        italicBtn.title = uiT("ui.vbide.themes.italic");
        italicBtn.setAttribute("aria-label", `${uiT(spec.labelKey)} ${uiT("ui.vbide.themes.italic")}`);
        italicBtn.setAttribute("aria-pressed", String(style.italic));
        italicBtn.style.fontStyle = "italic";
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

    // Editor & Debug tab
    const addSection = (headingKey: string): HTMLDivElement => {
      const h = document.createElement("div");
      h.className = "theme-section-head";
      h.textContent = uiT(headingKey);
      controlsHost.appendChild(h);
      const grid = document.createElement("div");
      grid.className = "theme-grid";
      controlsHost.appendChild(grid);
      return grid;
    };

    const baseGrid = addSection("ui.vbide.themes.sectionBase");
    // Base mode toggle row (Dark / Light)
    const baseRow = document.createElement("div");
    baseRow.className = "theme-color-row";
    const baseLabel = document.createElement("span");
    baseLabel.className = "theme-color-label";
    baseLabel.textContent = uiT("ui.vbide.themes.baseMode");
    const baseSelect = document.createElement("select");
    baseSelect.className = "theme-base-select";
    const addBaseOpt = (value: string, text: string): void => {
      const opt = document.createElement("option");
      opt.value = value;
      opt.textContent = text;
      baseSelect.appendChild(opt);
    };
    addBaseOpt("dark", uiT("ui.vbide.settings.theme.dark"));
    addBaseOpt("light", uiT("ui.vbide.settings.theme.light"));
    addBaseOpt("hc-dark", "High contrast dark");
    addBaseOpt("hc-light", "High contrast light");
    baseSelect.value = draft.highContrast
      ? (draft.base === "light" ? "hc-light" : "hc-dark")
      : draft.base;
    baseSelect.addEventListener("change", () => {
      draft.base = baseSelect.value === "light" || baseSelect.value === "hc-light" ? "light" : "dark";
      draft.highContrast = baseSelect.value === "hc-dark" || baseSelect.value === "hc-light";
      markDirtyAndPreview();
    });
    baseRow.append(baseLabel, baseSelect);
    baseGrid.appendChild(baseRow);

    baseGrid.appendChild(
      buildColorControl(uiT("ui.vbide.themes.accent"), draft.accent, (hex) => {
        draft.accent = hex;
        markDirtyAndPreview();
      }),
    );

    const surfaceGrid = addSection("ui.vbide.themes.sectionSurface");
    for (const spec of COLOR_ROWS.filter((c) => c.group === "surface")) {
      surfaceGrid.appendChild(
        buildColorControl(uiT(spec.labelKey), draft.colors[spec.key], (hex) => {
          draft.colors[spec.key] = hex;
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

  select.addEventListener("change", () => {
    closeNameBar();
    selectedTheme = select.value;
    draft = resolveThemeDraft(selectedTheme, currentSettings().customThemes, systemPrefersLight());
    dirty = false;
    callbacks.saveSettings({ theme: selectedTheme });
    renderPreview();
    renderControls();
    renderActionState();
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
    renderPreview();
    renderControls();
    renderActionState();
  });

  nameConfirmBtn.addEventListener("click", commitNameBar);
  nameCancelBtn.addEventListener("click", closeNameBar);
  nameInput.addEventListener("keydown", (event) => {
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
