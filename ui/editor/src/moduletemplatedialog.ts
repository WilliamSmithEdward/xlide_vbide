/*
 * New Module from Template modal: lets developers pick an Option Explicit-compliant VBA
 * module archetype, customize its name, preview the generated code, and insert it into the
 * active project or copy/insert into the active editor.
 */

import "./i18nCatalog.js";
import { uiT } from "./i18n.js";
import { openModal } from "./modal.js";
import { MODULE_TEMPLATES, renderModuleTemplate } from "./moduletemplates.js";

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
  close.className = "toolbar-button";
  close.dataset.sf = "xl-toolbar-btn";
  close.title = uiT("ui.vbide.settings.closeEsc");
  close.setAttribute("aria-label", uiT("ui.vbide.tabs.menuClose"));
  close.innerHTML = '<span class="codicon codicon-close" aria-hidden="true"></span>';
  close.addEventListener("click", () => dismiss());
  head.append(title, close);

  let selectedId = MODULE_TEMPLATES[0]!.id;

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
  nameRow.append(nameLabel, nameInput);

  const preview = document.createElement("pre");
  preview.id = "template-preview";
  preview.className = "template-preview";

  const updatePreview = (): void => {
    const rendered = renderModuleTemplate(selectedId, nameInput.value);
    preview.textContent = rendered?.source ?? "";
    for (const btn of list.querySelectorAll<HTMLButtonElement>("[data-tpl-id]")) {
      const active = btn.dataset.tplId === selectedId;
      btn.classList.toggle("active", active);
      btn.setAttribute("aria-selected", String(active));
    }
  };

  for (const tpl of MODULE_TEMPLATES) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "template-item";
    btn.dataset.tplId = tpl.id;
    btn.setAttribute("role", "option");

    const tName = document.createElement("span");
    tName.className = "template-item-title";
    tName.textContent = uiT(tpl.titleKey);

    const tDesc = document.createElement("span");
    tDesc.className = "template-item-desc";
    tDesc.textContent = uiT(tpl.descKey);

    btn.append(tName, tDesc);
    btn.addEventListener("click", () => {
      selectedId = tpl.id;
      nameInput.value = tpl.defaultName;
      updatePreview();
    });
    list.appendChild(btn);
  }

  nameInput.addEventListener("input", updatePreview);
  updatePreview();

  const footer = document.createElement("div");
  footer.className = "modal-buttons";

  const insertEditorBtn = document.createElement("button");
  insertEditorBtn.type = "button";
  insertEditorBtn.id = "template-insert-editor";
  insertEditorBtn.className = "modal-button";
  insertEditorBtn.textContent = uiT("ui.vbide.templates.insertInEditor");
  insertEditorBtn.addEventListener("click", () => {
    const rendered = renderModuleTemplate(selectedId, nameInput.value);
    if (rendered) {
      host.insertIntoActiveEditor(rendered.source);
      dismiss();
    }
  });

  const createBtn = document.createElement("button");
  createBtn.type = "button";
  createBtn.id = "template-create";
  createBtn.className = "modal-button primary";
  createBtn.textContent = uiT("ui.vbide.templates.createModule");
  createBtn.addEventListener("click", () => {
    const rendered = renderModuleTemplate(selectedId, nameInput.value);
    if (rendered) {
      host.insertTemplate(rendered.template.componentKind, rendered.name, rendered.source);
      dismiss();
    }
  });

  footer.append(insertEditorBtn, createBtn);
  card.append(head, list, nameRow, preview, footer);
}
