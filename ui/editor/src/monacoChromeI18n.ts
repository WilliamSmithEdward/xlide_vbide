/*
 * Live-reactive localization for Monaco Editor registries (`EditorExtensionsRegistry` and
 * `MenuRegistry`) whose English labels are captured once during module initialization before
 * XLIDE's language setting arrives from the host.
 */

import * as monaco from "monaco-editor/editor/editor.api.js";
import { EditorExtensionsRegistry } from "monaco-editor/editor/browser/editorExtensions.js";
import { MenuId, MenuRegistry } from "monaco-editor/platform/actions/common/actions.js";
import { QuickPick } from "monaco-editor/platform/quickinput/browser/quickInput.js";
import { QuickTree } from "monaco-editor/platform/quickinput/browser/tree/quickTree.js";
import { ActionWidgetService } from "monaco-editor/platform/actionWidget/browser/actionWidget.js";
import { onDidChangeUiLanguage, uiT } from "./i18n.js";
import {
  hasMonacoNlsMapping,
  localizeActionWidgetItems,
  setMonacoNlsTranslator,
  translateMonacoString,
  type ActionWidgetItemLike,
} from "./monacoNls.js";

const originalActionLabels = new WeakMap<object, string>();
const originalMenuTitles = new WeakMap<object, string>();
const originalMenuShortTitles = new WeakMap<object, string>();

const menuIds = MenuId as unknown as Readonly<Record<string, unknown>>;
const MONITORED_MENU_NAMES = [
  "EditorContext",
  "EditorContextCopy",
  "EditorContextPeek",
  "CommandPalette",
  "SimpleEditorContext",
] as const;

type MutableLocalizedTitle = {
  value?: string;
  original?: string;
  mnemonicTitle?: string;
};
type MutableTitleHost = {
  title?: string | MutableLocalizedTitle;
  shortTitle?: string | MutableLocalizedTitle;
};

function updateLocalizedField(host: Record<string, unknown>, field: "title" | "shortTitle"): void {
  const current = host[field];
  if (typeof current === "string") {
    const map = field === "title" ? originalMenuTitles : originalMenuShortTitles;
    let orig = map.get(host);
    if (orig === undefined) {
      if (!hasMonacoNlsMapping(current)) {
        return;
      }
      orig = current;
      map.set(host, orig);
    }
    host[field] = translateMonacoString(orig);
    return;
  }
  if (current && typeof current === "object") {
    const obj = current as MutableLocalizedTitle;
    // Handle `{ ...localize2(...), mnemonicTitle: localize(...) }` where spread froze `value` at load time.
    const desc = Object.getOwnPropertyDescriptor(obj, "value");
    const candidate =
      typeof obj.original === "string"
        ? obj.original
        : typeof obj.value === "string"
          ? obj.value
          : null;
    if (candidate && hasMonacoNlsMapping(candidate)) {
      const translated = translateMonacoString(candidate);
      if (desc && desc.writable) {
        obj.value = translated;
      }
      if (typeof obj.mnemonicTitle === "string") {
        obj.mnemonicTitle = translated;
      }
    }
  }
}

function updateTitleHost(host: MutableTitleHost | undefined): void {
  if (!host || typeof host !== "object") {
    return;
  }
  const rec = host as unknown as Record<string, unknown>;
  updateLocalizedField(rec, "title");
  updateLocalizedField(rec, "shortTitle");
}

function updateActionLabel(action: object): void {
  const mutable = action as unknown as { label?: string; alias?: string };
  if (typeof mutable.label !== "string") {
    return;
  }
  let orig = originalActionLabels.get(action);
  if (orig === undefined) {
    const candidate = mutable.alias || mutable.label;
    if (!hasMonacoNlsMapping(candidate)) {
      return;
    }
    orig = candidate;
    originalActionLabels.set(action, orig);
  }
  mutable.label = translateMonacoString(orig);
}

/** Re-applies active UI language translations to Monaco's registered actions, mounted editors, and menus. */
export function refreshMonacoChromeLocalization(): void {
  const typeToNarrow = uiT("ui.vbide.monaco.typeToNarrow");
  QuickPick.DEFAULT_ARIA_LABEL = typeToNarrow;
  QuickTree.DEFAULT_ARIA_LABEL = typeToNarrow;

  const editorAriaLabel = uiT("ui.vbide.monaco.editorContent");
  const progressAriaLabel = uiT("ui.vbide.monaco.progress");

  for (const action of EditorExtensionsRegistry.getEditorActions()) {
    updateActionLabel(action);
  }

  for (const editor of monaco.editor.getEditors()) {
    editor.updateOptions({ ariaLabel: editorAriaLabel });
    const withGetActions = editor as unknown as { getActions?: () => Iterable<object> };
    const actions = withGetActions.getActions?.() ?? editor.getSupportedActions();
    for (const action of actions) {
      updateActionLabel(action);
    }
  }

  if (typeof document !== "undefined") {
    for (const el of document.querySelectorAll<HTMLElement>(
      ".monaco-progress-container[aria-label]",
    )) {
      el.setAttribute("aria-label", progressAriaLabel);
    }
  }

  const registry = MenuRegistry as unknown as {
    getCommands?: () => Map<string, MutableTitleHost>;
    getMenuItems: (id: unknown) => Iterable<{
      command?: MutableTitleHost;
      title?: string | { value: string; original: string };
    }>;
  };
  const commands = registry.getCommands?.();
  if (commands) {
    for (const command of commands.values()) {
      updateTitleHost(command);
    }
  }

  for (const name of MONITORED_MENU_NAMES) {
    const id = menuIds[name];
    if (id === undefined) {
      continue;
    }
    for (const entry of registry.getMenuItems(id)) {
      if (entry.command) {
        updateTitleHost(entry.command);
      } else {
        updateTitleHost(entry);
      }
    }
  }
}

let installed = false;
let actionWidgetPatched = false;

/**
 * Wraps `ActionWidgetService.prototype.show` so Monaco Code Action group headers ("Quick Fix",
 * "Extract", "Inline", "Rewrite", "Move", "Surround With", "Source Action", "More Actions..."),
 * which Monaco freezes at module-load time in `codeActionMenu.js`, resolve dynamically against the
 * active XLIDE UI language every time the menu opens (#606).
 */
function patchActionWidgetLocalization(): void {
  if (actionWidgetPatched) {
    return;
  }
  const proto = ActionWidgetService.prototype as unknown as {
    show?: (
      user: string,
      supportsPreview: boolean,
      items: readonly ActionWidgetItemLike[],
      ...rest: unknown[]
    ) => unknown;
  };
  if (typeof proto.show !== "function") {
    return;
  }
  actionWidgetPatched = true;
  const originalShow = proto.show;
  proto.show = function (user, supportsPreview, items, ...rest) {
    const localized = Array.isArray(items) ? localizeActionWidgetItems(items) : items;
    return originalShow.call(this, user, supportsPreview, localized, ...rest);
  };
}

/** Connects Monaco's NLS bridge to `uiT` and refreshes built-in Monaco menus on every locale change. */
export function installMonacoChromeLocalization(): void {
  setMonacoNlsTranslator((key, params) => uiT(key, params));
  patchActionWidgetLocalization();
  refreshMonacoChromeLocalization();
  if (!installed) {
    installed = true;
    onDidChangeUiLanguage(() => {
      refreshMonacoChromeLocalization();
    });
  }
}
