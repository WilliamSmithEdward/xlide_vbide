/*
 * End-to-end C# host message localizer.
 *
 * Maps structured host message codes (or known raw English runtime/status strings returned by
 * ImmediateReader.cs and AddInSession.Scm.GitQueries.cs) to canonical `ui.vbide.host.*` keys
 * resolved through `uiT(...)` across all 24 languages.
 */

export type HostTranslateFn = (key: string, params?: Record<string, string>) => string;

const KNOWN_EXACT_MESSAGES: Readonly<Record<string, string>> = {
  "The debugger is no longer paused; the line was not executed.":
    "ui.vbide.host.immediate.notPaused",
  "An Immediate evaluation is already in progress.": "ui.vbide.host.immediate.alreadyEvaluating",
  "The native Immediate window is unavailable. The debugger was not reset.":
    "ui.vbide.host.immediate.unavailable",
  "The native Immediate caret could not be located.": "ui.vbide.host.immediate.caretMissing",
  "The native Immediate caret could not be positioned.":
    "ui.vbide.host.immediate.caretPositionFailed",
  "The native Immediate window did not accept the complete line; it was not executed.":
    "ui.vbide.host.immediate.lineNotAccepted",
  "The native evaluation completed, but its output could not be read in full. Do not retry statements with side effects automatically.":
    "ui.vbide.host.immediate.outputIncomplete",
  "save the workbook first: an unsaved workbook has no path and no identity that survives a restart":
    "ui.vbide.scm.stateUnsaved",
};

const STRUCTURED_CODES: Readonly<Record<string, string>> = {
  "immediate.notPaused": "ui.vbide.host.immediate.notPaused",
  "immediate.alreadyEvaluating": "ui.vbide.host.immediate.alreadyEvaluating",
  "immediate.unavailable": "ui.vbide.host.immediate.unavailable",
  "immediate.caretMissing": "ui.vbide.host.immediate.caretMissing",
  "immediate.caretPositionFailed": "ui.vbide.host.immediate.caretPositionFailed",
  "immediate.lineNotAccepted": "ui.vbide.host.immediate.lineNotAccepted",
  "immediate.outputIncomplete": "ui.vbide.host.immediate.outputIncomplete",
  "scm.unsaved": "ui.vbide.scm.stateUnsaved",
};

/**
 * Resolves a host-originated status or error message to the active UI language when a known
 * structured code or exact C# host message matches; otherwise returns `raw` untouched.
 */
export function localizeHostMessage(
  raw: string,
  translate: HostTranslateFn,
  code?: string,
  params?: Record<string, string>,
): string {
  if (code && Object.prototype.hasOwnProperty.call(STRUCTURED_CODES, code)) {
    return translate(STRUCTURED_CODES[code]!, params);
  }
  const trimmed = raw.trim();
  if (Object.prototype.hasOwnProperty.call(KNOWN_EXACT_MESSAGES, trimmed)) {
    return translate(KNOWN_EXACT_MESSAGES[trimmed]!, params);
  }
  const unsavedMatch = /^(.+) has never been saved; save it first$/i.exec(trimmed);
  if (unsavedMatch) {
    return translate("ui.vbide.host.scm.neverSaved", { file: unsavedMatch[1]! });
  }
  const evalFailMatch = /^Native Immediate evaluation failed:\s*(.+)$/.exec(trimmed);
  if (evalFailMatch) {
    return translate("ui.vbide.host.immediate.evalFailed", { error: evalFailMatch[1]! });
  }
  return raw;
}
