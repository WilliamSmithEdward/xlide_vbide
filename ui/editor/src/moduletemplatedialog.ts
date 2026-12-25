/*
 * New Module from Template modal: lets developers pick a built-in or user-saved custom
 * VBA module archetype, customize its name, edit the code live, save custom templates
 * across sessions, and insert into the active project or editor.
 */

import "./i18nCatalog.js";
import { uiT } from "./i18n.js";
import { openModal } from "./modal.js";
import {
  MODULE_TEMPLATES,
  parseCustomTemplates,
  renderCustomModuleTemplate,
  renderModuleTemplate,
  sanitizeModuleName,
  serializeCustomTemplates,
  type CustomModuleTemplate,
} from "./moduletemplates.js";
import { readUiPreference, writeUiPreference } from "./preferences.js";

const CUSTOM_TEMPLATES_PREF = "customModuleTemplates";

export interface ModuleTemplateDialogHost {
  insertTemplate(kind: 1 | 2, name: string, source: string): void;
  insertIntoActiveEditor(source: string): boolean;
}

export function openModuleTemplateDialog(host: ModuleTemplateDialogHost): void {
  const { card, dismiss } = openModal({
    backdropId: "template-backdrop",
    cardId: "template-card",
    label: uiT("ui.vbide.templates.title"),
  });

  const head = document.createElement("div");
  head.className = "modal-head";
  const title = document.createElement("h2");
  title.className = "health-title";
  title.textContent = uiT("ui.vbide.templates.title");

  const close = document.createElement("button");
  close.type = "button";
  close.id = "template-close";
  close.className = "modal-close";
  close.title = uiT("ui.vbide.settings.closeEsc");
  close.setAttribute("aria-label", uiT("ui.vbide.tabs.menuClose"));
  close.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';
  close.addEventListener("click", () => dismiss());
  head.append(title, close);

  let customTemplates: CustomModuleTemplate[] = parseCustomTemplates(
    readUiPreference(CUSTOM_TEMPLATES_PREF),
  );
  let selectedId = MODULE_TEMPLATES[0]!.id;
  let selectedKind: 1 | 2 = MODULE_TEMPLATES[0]!.componentKind;

  const list = document.createElement("div");
  list.id = "template-list";
  list.className = "template-list";
  list.setAttribute("role", "listbox");
  list.setAttribute("aria-label", uiT("ui.vbide.templates.title"));

  const nameRow = document.createElement("div");
  nameRow.className = "template-name-row";
  const nameLabel = document.createElement("label");
  nameLabel.htmlFor = "template-name-input";
  nameLabel.className = "template-name-label";
  nameLabel.textContent = uiT("ui.vbide.templates.moduleName");

  const nameInput = document.createElement("input");
  nameInput.type = "text";
  nameInput.id = "template-name-input";
  nameInput.className = "template-name-input";
  nameInput.dataset.sf = "xl-field";
  nameInput.value = MODULE_TEMPLATES[0]!.defaultName;

  const kindSelect = document.createElement("select");
  kindSelect.id = "template-kind-select";
  kindSelect.className = "template-kind-select";
  kindSelect.dataset.sf = "xl-field";
  const optBas = document.createElement("option");
  optBas.value = "1";
  optBas.textContent = ".bas";
  const optCls = document.createElement("option");
  optCls.value = "2";
  optCls.textContent = ".cls";
  kindSelect.append(optBas, optCls);
  kindSelect.value = String(selectedKind);
  kindSelect.addEventListener("change", () => {
    selectedKind = kindSelect.value === "2" ? 2 : 1;
  });

  nameRow.append(nameLabel, nameInput, kindSelect);

  const preview = document.createElement("textarea");
  preview.id = "template-preview";
  preview.className = "template-preview";
  preview.spellcheck = false;

  const syncSelectionStyles = (): void => {
    for (const btn of list.querySelectorAll<HTMLButtonElement>("[data-tpl-id]")) {
      const active = btn.dataset.tplId === selectedId;
      btn.classList.toggle("active", active);
      btn.setAttribute("aria-selected", String(active));
    }
  };

  const loadSelectedIntoPreview = (): void => {
    const custom = customTemplates.find((c) => c.id === selectedId);
    if (custom) {
      const rendered = renderCustomModuleTemplate(custom, nameInput.value);
      selectedKind = rendered.componentKind;
      kindSelect.value = String(selectedKind);
      preview.value = rendered.source;
      syncSelectionStyles();
      return;
    }
    const rendered = renderModuleTemplate(selectedId, nameInput.value);
    if (rendered) {
      selectedKind = rendered.template.componentKind;
      kindSelect.value = String(selectedKind);
      preview.value = rendered.source;
    }
    syncSelectionStyles();
  };

  const renderList = (): void => {
    const frag = document.createDocumentFragment();
    for (const tpl of MODULE_TEMPLATES) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "template-item";
      btn.dataset.tplId = tpl.id;
      btn.setAttribute("role", "option");

      const tHead = document.createElement("div");
      tHead.className = "template-item-head";
      const tName = document.createElement("span");
      tName.className = "template-item-title";
      tName.textContent = uiT(tpl.titleKey);
      const tExt = document.createElement("span");
      tExt.className = "template-item-ext";
      tExt.textContent = tpl.componentKind === 2 ? ".cls" : ".bas";
      tHead.append(tName, tExt);

      const tDesc = document.createElement("span");
      tDesc.className = "template-item-desc";
      tDesc.textContent = uiT(tpl.descKey);

      btn.append(tHead, tDesc);
      btn.addEventListener("click", () => {
        selectedId = tpl.id;
        nameInput.value = tpl.defaultName;
        loadSelectedIntoPreview();
      });
      frag.appendChild(btn);
    }

    for (const custom of customTemplates) {
      const btn = document.createElement("button");
      btn.type = "button";
      btn.className = "template-item template-item-custom";
      btn.dataset.tplId = custom.id;
      btn.setAttribute("role", "option");

      const tHead = document.createElement("div");
      tHead.className = "template-item-head";
      const tName = document.createElement("span");
      tName.className = "template-item-title";
      tName.textContent = custom.title;

      const tRight = document.createElement("span");
      tRight.className = "template-item-right";
      const tExt = document.createElement("span");
      tExt.className = "template-item-ext";
      tExt.textContent = custom.componentKind === 2 ? ".cls" : ".bas";

      const del = document.createElement("span");
      del.className = "template-item-del";
      del.setAttribute("role", "button");
      del.title = uiT("ui.vbide.themes.delete");
      del.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';
      del.addEventListener("click", (e) => {
        e.stopPropagation();
        customTemplates = customTemplates.filter((c) => c.id !== custom.id);
        writeUiPreference(CUSTOM_TEMPLATES_PREF, serializeCustomTemplates(customTemplates));
        if (selectedId === custom.id) {
          selectedId = MODULE_TEMPLATES[0]!.id;
          nameInput.value = MODULE_TEMPLATES[0]!.defaultName;
        }
        renderList();
        loadSelectedIntoPreview();
      });

      tRight.append(tExt, del);
      tHead.append(tName, tRight);
      btn.appendChild(tHead);
      btn.addEventListener("click", () => {
        selectedId = custom.id;
        nameInput.value = custom.defaultName;
        loadSelectedIntoPreview();
      });
      frag.appendChild(btn);
    }

    list.replaceChildren(frag);
    syncSelectionStyles();
  };

  nameInput.addEventListener("input", loadSelectedIntoPreview);
  renderList();
  loadSelectedIntoPreview();

  const footer = document.createElement("div");
  footer.className = "modal-buttons";

  const saveCustomBtn = document.createElement("button");
  saveCustomBtn.type = "button";
  saveCustomBtn.id = "template-save-custom";
  saveCustomBtn.className = "modal-button";
  saveCustomBtn.textContent = uiT("ui.vbide.themes.saveAs");
  saveCustomBtn.addEventListener("click", () => {
    const body = preview.value.trim();
    if (!body) return;
    const modName = sanitizeModuleName(nameInput.value, "ModCustom");
    const entry: CustomModuleTemplate = {
      id: `custom-${Date.now()}`,
      title: modName,
      componentKind: selectedKind,
      defaultName: modName,
      body,
    };
    customTemplates = [...customTemplates, entry];
    writeUiPreference(CUSTOM_TEMPLATES_PREF, serializeCustomTemplates(customTemplates));
    selectedId = entry.id;
    renderList();
    syncSelectionStyles();
  });

  const insertEditorBtn = document.createElement("button");
  insertEditorBtn.type = "button";
  insertEditorBtn.id = "template-insert-editor";
  insertEditorBtn.className = "modal-button";
  insertEditorBtn.textContent = uiT("ui.vbide.templates.insertInEditor");
  insertEditorBtn.addEventListener("click", () => {
    if (preview.value) {
      host.insertIntoActiveEditor(preview.value);
      dismiss();
    }
  });

  const createBtn = document.createElement("button");
  createBtn.type = "button";
  createBtn.id = "template-create";
  createBtn.className = "modal-button primary";
  createBtn.textContent = uiT("ui.vbide.templates.createModule");
  createBtn.addEventListener("click", () => {
    if (preview.value) {
      const modName = sanitizeModuleName(nameInput.value, "ModCustom");
      host.insertTemplate(selectedKind, modName, preview.value);
      dismiss();
    }
  });

  footer.append(saveCustomBtn, insertEditorBtn, createBtn);
  card.append(head, list, nameRow, preview, footer);
}
