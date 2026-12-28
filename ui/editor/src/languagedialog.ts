/*
 * Startup Language Welcome and Select Language modal (#438).
 *
 * Uses the shared openModal scaffold with explicit comfortable inset padding (#language-welcome-card)
 * and previews the dialog copy and AI-generation disclaimer in whichever language is currently
 * selected in the dropdown before the developer presses Apply.
 */

import {
  LOCALIZATION_ISSUES_URL,
  LOCALIZATION_POPUP_COPY,
  LOCALIZATION_README_URL,
  XLIDE_LANGUAGE_OPTIONS,
  normalizeXlideLanguage,
  resolveInitialPopupLanguage,
  textDirectionForLanguage,
  uiT,
  type XlideLanguage,
} from "./i18n.js";
import "./i18nCatalog.js";
import { createModalCloseButton, focusExistingModal, openModal } from "./modal.js";
import { currentSettings } from "./settings.js";
import { sf } from "./sf.js";
import type { WelcomeStepIndicator } from "./welcomequeue.js";

export interface LanguageDialogHandlers {
  apply(language: XlideLanguage, dontShowAgain: boolean): void;
  updateDismissed(dontShowAgain: boolean): void;
  openExternal(url: string): void;
  closed?: (appliedLanguage: XlideLanguage | null) => void;
}

export interface LanguageDialogOptions {
  /** Whether to show the "Don't show this again" checkbox (shown on startup and by default). */
  showDontShowAgain?: boolean;
  /** Optional step indicator shown in the header when 2+ startup announcements are queued. */
  step?: WelcomeStepIndicator;
}

export interface LanguageDialogSnapshot {
  open: boolean;
  selectedLanguage: string;
  dir: string;
  title: string;
  stepText: string | null;
  dontShowAgainVisible: boolean;
  dontShowAgainChecked: boolean;
  disclaimer: string;
}

export function languageDialogSnapshot(): LanguageDialogSnapshot | null {
  const card = document.getElementById("language-welcome-card");
  if (!card) {
    return null;
  }
  const select = document.getElementById("language-welcome-select") as HTMLSelectElement | null;
  const checkbox = document.getElementById("language-welcome-dismiss") as HTMLInputElement | null;
  const title = document.getElementById("language-welcome-title");
  const stepBadge = document.getElementById("language-welcome-step");
  const disclaimer = document.getElementById("language-welcome-disclaimer");
  return {
    open: true,
    selectedLanguage: select?.value ?? "en",
    dir: card.getAttribute("dir") ?? "ltr",
    title: title?.textContent ?? "",
    stepText: stepBadge?.textContent ?? null,
    dontShowAgainVisible: checkbox !== null,
    dontShowAgainChecked: checkbox?.checked ?? false,
    disclaimer: disclaimer?.textContent ?? "",
  };
}

export function openLanguageDialog(
  handlers: LanguageDialogHandlers,
  options?: LanguageDialogOptions,
): void {
  if (focusExistingModal("language-welcome-backdrop", "#language-welcome-select")) {
    return;
  }

  const settings = currentSettings();
  const showDontShowAgain = options?.showDontShowAgain ?? true;
  const step = options?.step;
  const initialLanguage = resolveInitialPopupLanguage(settings.language, settings.detectedLanguage);
  const initialDismissed = settings.languageWelcomeDismissed;
  const initialCopy = LOCALIZATION_POPUP_COPY[initialLanguage];

  let appliedLanguage: XlideLanguage | null = null;
  let checkboxEl: HTMLInputElement | null = null;

  const { card, dismiss } = openModal({
    backdropId: "language-welcome-backdrop",
    cardId: "language-welcome-card",
    label: initialCopy.title,
    closed: () => {
      if (
        appliedLanguage === null &&
        checkboxEl &&
        checkboxEl.checked !== currentSettings().languageWelcomeDismissed
      ) {
        handlers.updateDismissed(checkboxEl.checked);
      }
      handlers.closed?.(appliedLanguage);
    },
  });

  const head = document.createElement("div");
  head.id = "language-welcome-head";
  head.className = "modal-head";

  const title = document.createElement("span");
  title.id = "language-welcome-title";

  const closeX = createModalCloseButton({
    id: "language-welcome-close",
    onClose: () => dismiss(),
  });

  if (step && step.total > 1) {
    const headActions = document.createElement("div");
    headActions.className = "welcome-head-actions";

    const stepBadge = document.createElement("span");
    stepBadge.id = "language-welcome-step";
    stepBadge.className = "welcome-step-badge";
    stepBadge.textContent = uiT("ui.vbide.welcome.stepOf", {
      current: step.current,
      total: step.total,
    });
    stepBadge.setAttribute(
      "aria-label",
      uiT("ui.vbide.welcome.stepAria", { current: step.current, total: step.total }),
    );
    headActions.append(stepBadge, closeX);
    head.append(title, headActions);
  } else {
    head.append(title, closeX);
  }

  const banner = document.createElement("div");
  banner.id = "language-welcome-banner";
  banner.className = "language-welcome-banner";
  const bannerBefore = document.createElement("span");
  const bannerLink = document.createElement("button");
  bannerLink.type = "button";
  bannerLink.id = "language-welcome-readme-link";
  bannerLink.className = "language-welcome-link";
  bannerLink.dir = "ltr";
  bannerLink.addEventListener("click", () => {
    handlers.openExternal(LOCALIZATION_README_URL);
  });
  const bannerAfter = document.createElement("span");
  banner.append(bannerBefore, bannerLink, bannerAfter);

  const field = document.createElement("div");
  field.className = "language-welcome-field";

  const label = document.createElement("label");
  label.id = "language-welcome-label";
  label.htmlFor = "language-welcome-select";

  const select = document.createElement("select");
  select.id = "language-welcome-select";
  select.dataset.sf = sf("xl-select");
  select.dir = "ltr";
  for (const option of XLIDE_LANGUAGE_OPTIONS) {
    const entry = document.createElement("option");
    entry.value = option.code;
    entry.lang = option.code;
    entry.textContent = option.nativeLabel;
    select.appendChild(entry);
  }
  select.value = initialLanguage;
  field.append(label, select);

  let checkboxRow: HTMLLabelElement | null = null;
  let dontShowLabel: HTMLSpanElement | null = null;
  if (showDontShowAgain) {
    checkboxRow = document.createElement("label");
    checkboxRow.className = "language-welcome-checkbox";

    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.id = "language-welcome-dismiss";
    checkbox.checked = initialDismissed;
    checkboxEl = checkbox;

    dontShowLabel = document.createElement("span");
    dontShowLabel.id = "language-welcome-dismiss-label";
    checkboxRow.append(checkbox, dontShowLabel);
  }

  const buttons = document.createElement("div");
  buttons.className = "modal-buttons language-welcome-buttons";

  const applyButton = document.createElement("button");
  applyButton.type = "button";
  applyButton.id = "language-welcome-apply";
  applyButton.className = "modal-button primary";

  const closeButton = document.createElement("button");
  closeButton.type = "button";
  closeButton.id = "language-welcome-cancel";
  closeButton.className = "modal-button";

  buttons.append(applyButton, closeButton);

  const disclaimer = document.createElement("p");
  disclaimer.id = "language-welcome-disclaimer";
  disclaimer.className = "language-welcome-disclaimer";
  const disclaimerBefore = document.createElement("span");
  const disclaimerLink = document.createElement("button");
  disclaimerLink.type = "button";
  disclaimerLink.id = "language-welcome-issues-link";
  disclaimerLink.className = "language-welcome-link";
  disclaimerLink.dir = "ltr";
  disclaimerLink.addEventListener("click", () => {
    handlers.openExternal(LOCALIZATION_ISSUES_URL);
  });
  const disclaimerAfter = document.createElement("span");
  disclaimer.append(disclaimerBefore, disclaimerLink, disclaimerAfter);

  card.append(head, banner, field);
  if (checkboxRow) {
    card.appendChild(checkboxRow);
  }
  card.append(buttons, disclaimer);

  const paintCopy = (lang: XlideLanguage): void => {
    const copy = Object.hasOwn(LOCALIZATION_POPUP_COPY, lang)
      ? LOCALIZATION_POPUP_COPY[lang]
      : LOCALIZATION_POPUP_COPY.en;
    const dir = textDirectionForLanguage(lang);
    card.lang = lang;
    card.dir = dir;
    card.setAttribute("aria-label", copy.title);
    title.textContent = copy.title;
    closeX.title = uiT("ui.vbide.lang.closeEsc", { close: copy.closeButton });
    closeX.setAttribute("aria-label", copy.closeButton);
    bannerBefore.textContent = copy.bannerBefore;
    bannerLink.textContent = copy.bannerLinkText;
    bannerAfter.textContent = copy.bannerAfter;
    label.textContent = copy.languageLabel;
    if (dontShowLabel) {
      dontShowLabel.textContent = copy.dontShowAgain;
    }
    applyButton.textContent = copy.applyButton;
    closeButton.textContent = copy.closeButton;
    disclaimerBefore.textContent = copy.disclaimerBefore;
    disclaimerLink.textContent = copy.disclaimerLinkText;
    disclaimerAfter.textContent = copy.disclaimerAfter;
  };

  paintCopy(initialLanguage);

  select.addEventListener("change", () => {
    paintCopy(normalizeXlideLanguage(select.value));
  });
  select.addEventListener("keydown", (event) => {
    if (event.key === "Enter") {
      event.preventDefault();
      applyButton.click();
    }
  });

  applyButton.addEventListener("click", () => {
    const chosen = normalizeXlideLanguage(select.value);
    appliedLanguage = chosen;
    const dismissed = checkboxEl ? checkboxEl.checked : currentSettings().languageWelcomeDismissed;
    handlers.apply(chosen, dismissed);
    dismiss();
  });

  closeButton.addEventListener("click", () => dismiss());

  select.focus();
}
