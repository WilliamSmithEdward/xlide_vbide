/** UI preferences share the native per-user store. localStorage is only the current WebView
 * cache and a migration source for older builds; it is never the cross-session authority. */
export type PreferenceKey =
  | "paneLayout"
  | "sourceControl"
  | "editorGroups"
  | "snippets"
  | "referencesDialog"
  | "depGraphDialog"
  | "projectReplaceDialog"
  | "workbookHealthDialog"
  | "moduleTemplateDialog"
  | "refMapDialog"
  | "codeStyleDialog"
  | "hotkeyPins"
  | "debugInlineValues"
  | "builtinSnippets"
  | "customModuleTemplates"
  | "profilerTimeout"
  | "breakpoints";
const legacyKeys: Record<PreferenceKey, string> = {
  paneLayout: "xlide.docks.v1",
  sourceControl: "xlide.scm.v1",
  editorGroups: "xlide.workspace.v1",
  // Never a legacy value: snippets arrived after the shared store did (#256). The name is
  // only where this WebView caches them between reloads.
  snippets: "xlide.snippets.v1",
  referencesDialog: "xlide.referencesDialog.layout",
  depGraphDialog: "xlide.depGraphDialog.layout",
  projectReplaceDialog: "xlide.projectReplaceDialog.layout",
  workbookHealthDialog: "xlide.workbookHealthDialog.layout",
  moduleTemplateDialog: "xlide.moduleTemplateDialog.layout",
  refMapDialog: "xlide.refMapDialog.layout",
  codeStyleDialog: "xlide.codeStyleDialog.layout",
  hotkeyPins: "xlide.hotkeyPins.v1",
  debugInlineValues: "xlide.debugInlineValues.v1",
  builtinSnippets: "xlide.builtinSnippets.v1",
  customModuleTemplates: "xlide.customModuleTemplates.v1",
  profilerTimeout: "xlide.profilerTimeout.v1",
  breakpoints: "xlide.breakpoints.v1",
};
const values = new Map<PreferenceKey, string>();
const foundOnLoad = new Set<PreferenceKey>();
const listeners = new Map<PreferenceKey, (value: string) => void>();
const notifying = new Set<PreferenceKey>();
let hydrated = false;
let save: ((key: PreferenceKey, value: string) => void) | null = null;

export function readUiPreference(key: PreferenceKey): string | null {
  if (values.has(key)) return values.get(key)!;
  try {
    const raw = localStorage.getItem(legacyKeys[key]);
    if (raw) {
      values.set(key, raw);
      foundOnLoad.add(key);
    }
    return raw;
  } catch {
    return null;
  }
}

export function writeUiPreference(
  key: PreferenceKey,
  value: string,
  options?: { notify?: boolean },
): void {
  values.set(key, value);
  try {
    localStorage.setItem(legacyKeys[key], value);
  } catch (error) {
    console.warn("[xlide] UI preference cache could not be written", error);
  }
  if (hydrated) save?.(key, value);
  if (options?.notify && !notifying.has(key)) {
    const listener = listeners.get(key);
    if (listener) {
      notifying.add(key);
      try {
        listener(value);
      } finally {
        notifying.delete(key);
      }
    }
  }
}

/** Reads a raw WebView-local storage key safely (returns null when storage is unavailable). */
export function readLocalCache(storageKey: string): string | null {
  try {
    return localStorage.getItem(storageKey);
  } catch {
    return null;
  }
}

/** Writes a raw WebView-local storage key safely (ignores storage errors). */
export function writeLocalCache(storageKey: string, value: string): void {
  try {
    localStorage.setItem(storageKey, value);
  } catch {
    // Storage may be disabled in restricted WebView environments.
  }
}

/** Parses a JSON string safely, returning `fallback` when absent, nullish, or malformed. */
export function parseJsonSafe<T>(raw: string | null | undefined, fallback: T): T {
  if (!raw) return fallback;
  try {
    const parsed = JSON.parse(raw) as unknown;
    return parsed === null || parsed === undefined ? fallback : (parsed as T);
  } catch {
    return fallback;
  }
}

/** Reads a JSON-encoded UI preference, returning `fallback` when absent or malformed. */
export function readJsonPreference<T>(key: PreferenceKey, fallback: T): T {
  return parseJsonSafe(readUiPreference(key), fallback);
}

/** Reads a JSON-object UI preference, returning `{}` when absent, non-object, or malformed. */
export function readJsonObjectPreference(key: PreferenceKey): Record<string, unknown> {
  const parsed = readJsonPreference<unknown>(key, null);
  return parsed && typeof parsed === "object" && !Array.isArray(parsed)
    ? (parsed as Record<string, unknown>)
    : {};
}

/** Merges fields into a JSON-object UI preference (`undefined` values delete keys). */
export function mergeJsonPreference(key: PreferenceKey, patch: Record<string, unknown>): void {
  const next = readJsonObjectPreference(key);
  for (const [field, value] of Object.entries(patch)) {
    if (value === undefined) delete next[field];
    else next[field] = value;
  }
  writeUiPreference(key, JSON.stringify(next));
}

export function watchUiPreference(key: PreferenceKey, apply: (value: string) => void): void {
  listeners.set(key, apply);
}

/** Hydrate after the host's ready handshake, before enabling writes of initial defaults.
 * A page reload retains its cache; a new Office process restores the shared native values. */
export function restoreUiPreferences(
  stored: Record<string, string>,
  writer: (key: PreferenceKey, value: string) => void,
  preferShared = true,
): void {
  hydrated = false;
  save = writer;
  for (const [key, apply] of listeners) {
    const raw = preferShared
      ? (stored[key] ?? values.get(key))
      : foundOnLoad.has(key)
        ? values.get(key)
        : (stored[key] ?? values.get(key));
    if (raw) {
      values.set(key, raw);
      try {
        localStorage.setItem(legacyKeys[key], raw);
      } catch {
        /* cache optional */
      }
      apply(raw);
    }
  }
  hydrated = true;
  for (const [key, value] of values) save(key, value);
}
